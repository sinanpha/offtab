//! Cửa sổ Windows 11 của OffTab Setup: Mica, thanh tiêu đề tự vẽ, sáng/tối theo hệ thống,
//! DPI theo màn hình, chuột + bàn phím, và một luồng phụ làm mọi việc nặng.

use std::cell::RefCell;
use std::collections::VecDeque;
use std::path::PathBuf;
use std::process::ExitCode;
use std::sync::mpsc::{channel, Receiver, Sender};
use std::sync::{Arc, Mutex};
use std::thread::JoinHandle;

use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{
    CloseHandle, GetLastError, ERROR_ALREADY_EXISTS, HWND, LPARAM, LRESULT, POINT, RECT, WPARAM,
};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, EndPaint, GetMonitorInfoW, InvalidateRect, MonitorFromPoint, ScreenToClient,
    MONITORINFO, MONITOR_DEFAULTTOPRIMARY, PAINTSTRUCT,
};
use windows::Win32::System::Com::{CoInitializeEx, CoUninitialize, COINIT_APARTMENTTHREADED};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Threading::CreateMutexW;
use windows::Win32::UI::Controls::WM_MOUSELEAVE;
use windows::Win32::UI::HiDpi::{
    GetDpiForMonitor, GetDpiForWindow, GetSystemMetricsForDpi, MDT_EFFECTIVE_DPI,
};
use windows::Win32::UI::Input::KeyboardAndMouse::{
    GetKeyState, ReleaseCapture, SetCapture, TrackMouseEvent, TME_LEAVE, TRACKMOUSEEVENT,
    VK_ESCAPE, VK_RETURN, VK_SHIFT, VK_SPACE, VK_TAB,
};
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyIcon, DestroyWindow, DispatchMessageW, FindWindowW,
    GetClientRect, GetMessageW, GetWindowRect, IsIconic, LoadCursorW, LoadImageW, PostMessageW,
    PostQuitMessage, RegisterClassExW, SendMessageW, SetForegroundWindow, SetWindowPos, ShowWindow,
    TranslateMessage, HICON, HTCAPTION, HTCLIENT, ICON_BIG, ICON_SMALL, IDC_ARROW, IMAGE_ICON,
    LR_DEFAULTCOLOR, MSG, SM_CXICON, SM_CXSMICON, SWP_FRAMECHANGED, SWP_NOACTIVATE, SWP_NOMOVE,
    SWP_NOSIZE, SWP_NOZORDER, SW_MINIMIZE, SW_RESTORE, SW_SHOW, WINDOW_EX_STYLE, WM_ACTIVATE,
    WM_APP, WM_CAPTURECHANGED, WM_CLOSE, WM_DESTROY, WM_DPICHANGED, WM_DWMCOLORIZATIONCOLORCHANGED,
    WM_ERASEBKGND, WM_KEYDOWN, WM_LBUTTONDOWN, WM_LBUTTONUP, WM_MOUSEMOVE, WM_NCCALCSIZE,
    WM_NCHITTEST, WM_PAINT, WM_SETICON, WM_SETTINGCHANGE, WNDCLASSEXW, WS_CAPTION, WS_MINIMIZEBOX,
    WS_OVERLAPPED,
};

use crate::cli::GuiStart;
use crate::detect::Bitness;
use crate::install::{self, Paths};
use crate::machine::{read_machine_state, OfficeSummary};
use crate::registry::{OfficeApp, Reg};
use crate::ui::gfx::{self, Canvas, Rgba};
use crate::ui::layout::{hit, layout, R, TITLE_H, WINDOW_H, WINDOW_W};
use crate::ui::model::{Command, KeyIntent, Model, Target, UiEvent};
use crate::ui::paint::paint;
use crate::ui::theme::{self, Palette};
use crate::{payload, ui};

const CLASS: PCWSTR = w!("OffTabSetupWindow");
/// Luồng phụ có kết quả trong hàng đợi.
const WM_WORKER: u32 = WM_APP + 1;

// ---------------------------------------------------------------- luồng phụ

enum Job {
    Install(Result<OfficeSummary, String>),
    SetMaster(bool, Bitness),
    SetApp(OfficeApp, bool, Bitness),
    SetStrip(bool),
    Uninstall,
    Refresh,
    Sweep,
}

type Inbox = Arc<Mutex<VecDeque<UiEvent>>>;

/// Đầu gửi của luồng phụ: xếp sự kiện vào hàng đợi rồi báo cửa sổ bằng `WM_WORKER`.
struct Outbox {
    hwnd: isize,
    inbox: Inbox,
}

impl Outbox {
    fn send(&self, ev: UiEvent) {
        if let Ok(mut q) = self.inbox.lock() {
            q.push_back(ev);
        }
        unsafe {
            let _ = PostMessageW(
                Some(HWND(self.hwnd as *mut _)),
                WM_WORKER,
                WPARAM(0),
                LPARAM(0),
            );
        }
    }
}

fn worker(jobs: Receiver<Job>, out: Outbox) {
    // Lối tắt Start menu dùng COM (IShellLinkW).
    let com = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) };
    let reg = Reg::real();
    let paths = Paths::real();
    let self_exe = std::env::current_exe().unwrap_or_default();
    for job in jobs {
        let ev = match (&paths, job) {
            (_, Job::Refresh) => {
                let bin = paths.as_ref().map(|p| p.bin.clone()).unwrap_or_default();
                Some(UiEvent::StateRefreshed(read_machine_state(&reg, &bin)))
            }
            (Err(e), Job::Install(_)) => Some(UiEvent::InstallFinished(Err(e.clone()))),
            (_, Job::Install(Err(e))) => Some(UiEvent::InstallFinished(Err(e))),
            (Ok(p), Job::Install(Ok(office))) => {
                let payload = payload::embedded();
                let r = if payload.is_complete() {
                    install::install(&reg, p, &payload, &self_exe, &office, &mut |stage| {
                        out.send(UiEvent::Progress(stage))
                    })
                } else {
                    Err(ui::strings::NO_PAYLOAD_REASON.to_string())
                };
                Some(UiEvent::InstallFinished(r))
            }
            (Ok(p), Job::SetStrip(on)) => Some(UiEvent::JobFinished(install::set_strip(p, on))),
            (Err(e), Job::SetMaster(..) | Job::SetApp(..) | Job::SetStrip(_)) => {
                Some(UiEvent::JobFinished(Err(e.clone())))
            }
            (Ok(p), Job::SetMaster(on, b)) => {
                Some(UiEvent::JobFinished(install::set_master(&reg, p, on, b)))
            }
            (Ok(p), Job::SetApp(app, on, b)) => {
                Some(UiEvent::JobFinished(install::set_app(&reg, p, app, on, b)))
            }
            (Err(_), Job::Uninstall) => Some(UiEvent::UninstallFinished(0)),
            (Ok(p), Job::Uninstall) => {
                let deferred = install::uninstall(&reg, p, &self_exe);
                Some(UiEvent::UninstallFinished(install::count_leftovers(
                    &deferred, &self_exe,
                )))
            }
            (Err(_), Job::Sweep) => None,
            (Ok(p), Job::Sweep) => {
                install::sweep_old_files(&p.bin);
                None
            }
        };
        if let Some(ev) = ev {
            out.send(ev);
        }
    }
    if com.is_ok() {
        unsafe { CoUninitialize() };
    }
}

// ---------------------------------------------------------------- trạng thái cửa sổ

struct App {
    hwnd: HWND,
    model: Model,
    rects: Vec<(Target, R)>,
    hover: Option<Target>,
    pressed: Option<Target>,
    mouse: Option<(f32, f32)>,
    tracking: bool,
    dark: bool,
    pal: Palette,
    accent: Rgba,
    scale: f32,
    mica: bool,
    canvas: Canvas,
    dirty: bool,
    jobs: Option<Sender<Job>>,
    inbox: Inbox,
    icons: Vec<HICON>,
}

thread_local! {
    static APP: RefCell<Option<App>> = const { RefCell::new(None) };
}

/// Chạy `f` trên trạng thái cửa sổ (không có khi đang bị mượn: tin nhắn lồng thì bỏ qua).
fn with<T>(f: impl FnOnce(&mut App) -> T) -> Option<T> {
    APP.with(|c| {
        let mut g = c.try_borrow_mut().ok()?;
        g.as_mut().map(f)
    })
}

impl App {
    fn redraw(&mut self) {
        self.dirty = true;
        unsafe {
            let _ = InvalidateRect(Some(self.hwnd), None, false);
        }
    }

    /// Tính lại vùng bấm (sau đổi màn hình hay DPI) và mục đang hover dưới chuột.
    fn relayout(&mut self) {
        self.rects = layout(&self.model, self.scale);
        self.hover = self.mouse.and_then(|(x, y)| hit(&self.rects, x, y));
        if self
            .pressed
            .is_some_and(|p| !self.rects.iter().any(|(t, _)| *t == p))
        {
            self.pressed = None;
        }
        self.redraw();
    }

    fn render(&mut self) {
        let mut rc = RECT::default();
        unsafe {
            let _ = GetClientRect(self.hwnd, &mut rc);
        }
        let App {
            canvas,
            model,
            rects,
            hover,
            pressed,
            pal,
            accent,
            scale,
            mica,
            ..
        } = self;
        canvas.draw(rc.right, rc.bottom, |pm| {
            if !*mica {
                let (w, h) = (pm.width() as f32, pm.height() as f32);
                gfx::fill_rect(pm, 0.0, 0.0, w, h, pal.fallback_bg);
            }
            paint(pm, model, rects, *hover, *pressed, pal, *accent, *scale);
        });
        self.dirty = false;
    }

    fn submit(&mut self, cmd: Command) {
        let bitness = || {
            self.model
                .state
                .installed
                .as_ref()
                .map_or(Bitness::X64, |i| i.bitness)
        };
        let job = match cmd {
            Command::Install => Job::Install(self.model.state.office.clone()),
            Command::SetMaster(on) => Job::SetMaster(on, bitness()),
            Command::SetApp(a, on) => Job::SetApp(a, on, bitness()),
            Command::SetStrip(on) => Job::SetStrip(on),
            Command::Uninstall => Job::Uninstall,
            Command::Refresh => Job::Refresh,
            Command::Quit | Command::Minimize => return,
        };
        if let Some(tx) = &self.jobs {
            let _ = tx.send(job);
        }
    }

    fn apply_theme(&mut self) {
        self.dark = theme::system_dark();
        self.pal = theme::palette(self.dark);
        self.accent = theme::accent(self.dark);
        gfx::set_dark_mode(self.hwnd, self.dark);
        self.redraw();
    }

    /// Icon cửa sổ (resource id 1) ở cỡ nhỏ và lớn của DPI hiện tại.
    fn load_icons(&mut self) {
        let dpi = (self.scale * 96.0).round() as u32;
        let hinst = unsafe { GetModuleHandleW(None) }.ok();
        let mut fresh = Vec::new();
        for (which, metric) in [(ICON_SMALL, SM_CXSMICON), (ICON_BIG, SM_CXICON)] {
            unsafe {
                let size = GetSystemMetricsForDpi(metric, dpi);
                let Ok(h) = LoadImageW(
                    hinst.map(|m| m.into()),
                    PCWSTR(std::ptr::without_provenance(1)), /* MAKEINTRESOURCE(1) */
                    IMAGE_ICON,
                    size,
                    size,
                    LR_DEFAULTCOLOR,
                ) else {
                    continue;
                };
                let icon = HICON(h.0);
                SendMessageW(
                    self.hwnd,
                    WM_SETICON,
                    Some(WPARAM(which as usize)),
                    Some(LPARAM(icon.0 as isize)),
                );
                fresh.push(icon);
            }
        }
        for old in std::mem::replace(&mut self.icons, fresh) {
            unsafe {
                let _ = DestroyIcon(old);
            }
        }
    }
}

/// Đưa sự kiện vào mô hình rồi thực hiện các lệnh nó trả về (ngoài lúc đang mượn trạng thái,
/// vì `DestroyWindow` gửi tin nhắn lồng).
fn dispatch(hwnd: HWND, ev: UiEvent) {
    let cmds = with(|a| {
        let cmds = a.model.handle(ev);
        a.relayout();
        cmds
    })
    .unwrap_or_default();
    for cmd in cmds {
        match cmd {
            Command::Quit => unsafe {
                let _ = DestroyWindow(hwnd);
            },
            Command::Minimize => unsafe {
                let _ = ShowWindow(hwnd, SW_MINIMIZE);
            },
            other => {
                with(|a| a.submit(other));
            }
        }
    }
}

// ---------------------------------------------------------------- hình học cửa sổ

fn client_size(scale: f32) -> (i32, i32) {
    (
        (WINDOW_W * scale).round() as i32,
        (WINDOW_H * scale).round() as i32,
    )
}

/// Đặt cỡ cửa sổ để vùng client đúng `WINDOW_W×WINDOW_H` logical; `center` = vùng làm việc
/// để đặt giữa, `None` thì giữ góc trên trái.
fn fit_client(hwnd: HWND, scale: f32, center: Option<RECT>) {
    let (cw, ch) = client_size(scale);
    let (mut wr, mut cr) = (RECT::default(), RECT::default());
    unsafe {
        if GetWindowRect(hwnd, &mut wr).is_err() || GetClientRect(hwnd, &mut cr).is_err() {
            return;
        }
        let ow = wr.right - wr.left + cw - cr.right;
        let oh = wr.bottom - wr.top + ch - cr.bottom;
        let (x, y) = match center {
            Some(work) => (
                work.left + (work.right - work.left - ow) / 2,
                work.top + (work.bottom - work.top - oh) / 2,
            ),
            None => (wr.left, wr.top),
        };
        let _ = SetWindowPos(hwnd, None, x, y, ow, oh, SWP_NOZORDER | SWP_NOACTIVATE);
    }
}

fn lparam_xy(lp: LPARAM) -> (i32, i32) {
    (
        (lp.0 & 0xFFFF) as u16 as i16 as i32,
        ((lp.0 >> 16) & 0xFFFF) as u16 as i16 as i32,
    )
}

/// Thanh tiêu đề (trừ nút ─/✕) kéo được như caption thật.
fn is_caption(a: &App, x: f32, y: f32) -> bool {
    y < (TITLE_H * a.scale).round()
        && !matches!(hit(&a.rects, x, y), Some(Target::Minimize | Target::Close))
}

// ---------------------------------------------------------------- thủ tục cửa sổ

unsafe extern "system" fn wndproc(hwnd: HWND, msg: u32, wp: WPARAM, lp: LPARAM) -> LRESULT {
    match msg {
        // Cả cửa sổ là vùng client (DWM vẫn vẽ viền 1 px, bóng và bo góc).
        WM_NCCALCSIZE if wp.0 != 0 => LRESULT(0),
        WM_NCHITTEST => {
            let def = DefWindowProcW(hwnd, msg, wp, lp);
            if def.0 != HTCLIENT as isize {
                return def;
            }
            let (sx, sy) = lparam_xy(lp);
            let mut p = POINT { x: sx, y: sy };
            let _ = ScreenToClient(hwnd, &mut p);
            let caption = with(|a| is_caption(a, p.x as f32, p.y as f32)).unwrap_or(false);
            LRESULT(if caption { HTCAPTION } else { HTCLIENT } as isize)
        }
        WM_PAINT => {
            let mut ps = PAINTSTRUCT::default();
            let hdc = BeginPaint(hwnd, &mut ps);
            with(|a| {
                if a.dirty {
                    a.render();
                }
                a.canvas.blit(hdc);
            });
            let _ = EndPaint(hwnd, &ps);
            LRESULT(0)
        }
        WM_ERASEBKGND => LRESULT(1),
        WM_MOUSEMOVE => {
            let (x, y) = lparam_xy(lp);
            with(|a| {
                if !a.tracking {
                    let mut tme = TRACKMOUSEEVENT {
                        cbSize: std::mem::size_of::<TRACKMOUSEEVENT>() as u32,
                        dwFlags: TME_LEAVE,
                        hwndTrack: hwnd,
                        dwHoverTime: 0,
                    };
                    a.tracking = TrackMouseEvent(&mut tme).is_ok();
                }
                a.mouse = Some((x as f32, y as f32));
                let h = hit(&a.rects, x as f32, y as f32);
                if h != a.hover {
                    a.hover = h;
                    a.redraw();
                }
            });
            LRESULT(0)
        }
        WM_MOUSELEAVE => {
            with(|a| {
                a.tracking = false;
                a.mouse = None;
                if a.hover.take().is_some() {
                    a.redraw();
                }
            });
            LRESULT(0)
        }
        WM_LBUTTONDOWN => {
            let (x, y) = lparam_xy(lp);
            let down = with(|a| {
                a.pressed = hit(&a.rects, x as f32, y as f32);
                a.redraw();
                a.pressed
            })
            .flatten();
            if down.is_some() {
                SetCapture(hwnd);
            }
            LRESULT(0)
        }
        WM_LBUTTONUP => {
            let (x, y) = lparam_xy(lp);
            let (was, up) = with(|a| {
                let was = a.pressed.take();
                a.redraw();
                (was, hit(&a.rects, x as f32, y as f32))
            })
            .unwrap_or((None, None));
            let _ = ReleaseCapture();
            if let Some(t) = was.filter(|t| Some(*t) == up) {
                dispatch(hwnd, UiEvent::Click(t));
            }
            LRESULT(0)
        }
        WM_CAPTURECHANGED => {
            with(|a| {
                if a.pressed.take().is_some() {
                    a.redraw();
                }
            });
            LRESULT(0)
        }
        WM_KEYDOWN => {
            let key = match wp.0 as u16 {
                k if k == VK_TAB.0 => Some(if GetKeyState(VK_SHIFT.0 as i32) < 0 {
                    KeyIntent::Prev
                } else {
                    KeyIntent::Next
                }),
                // Bỏ lặp phím (bit 30 = phím đã đang nhấn) để giữ Space không gạt đi gạt lại.
                k if k == VK_RETURN.0 || k == VK_SPACE.0 => {
                    (lp.0 >> 30 & 1 == 0).then_some(KeyIntent::Activate)
                }
                k if k == VK_ESCAPE.0 => Some(KeyIntent::Escape),
                _ => None,
            };
            match key {
                Some(k) => {
                    dispatch(hwnd, UiEvent::Key(k));
                    LRESULT(0)
                }
                None => DefWindowProcW(hwnd, msg, wp, lp),
            }
        }
        WM_ACTIVATE => {
            if wp.0 & 0xFFFF != 0 {
                dispatch(hwnd, UiEvent::Activated);
            }
            DefWindowProcW(hwnd, msg, wp, lp)
        }
        WM_WORKER => {
            let events: Vec<UiEvent> = with(|a| match a.inbox.lock() {
                Ok(mut q) => q.drain(..).collect(),
                Err(_) => Vec::new(),
            })
            .unwrap_or_default();
            for ev in events {
                dispatch(hwnd, ev);
            }
            LRESULT(0)
        }
        WM_DPICHANGED => {
            let dpi = (wp.0 & 0xFFFF) as u32;
            let suggested = *(lp.0 as *const RECT);
            let _ = SetWindowPos(
                hwnd,
                None,
                suggested.left,
                suggested.top,
                suggested.right - suggested.left,
                suggested.bottom - suggested.top,
                SWP_NOZORDER | SWP_NOACTIVATE,
            );
            let scale = (dpi as f32 / 96.0).max(1.0);
            fit_client(hwnd, scale, None);
            with(|a| {
                a.scale = scale;
                a.load_icons();
                a.relayout();
            });
            LRESULT(0)
        }
        WM_SETTINGCHANGE => {
            let what = PCWSTR(lp.0 as *const u16);
            if !what.is_null() && what.to_string().is_ok_and(|s| s == "ImmersiveColorSet") {
                with(|a| a.apply_theme());
            }
            DefWindowProcW(hwnd, msg, wp, lp)
        }
        WM_DWMCOLORIZATIONCOLORCHANGED => {
            with(|a| {
                a.accent = theme::accent(a.dark);
                a.redraw();
            });
            DefWindowProcW(hwnd, msg, wp, lp)
        }
        // Đóng (✕, Alt+F4, thanh tác vụ) đi qua mô hình: đang cài/gỡ thì không đóng.
        WM_CLOSE => {
            dispatch(hwnd, UiEvent::Click(Target::Close));
            LRESULT(0)
        }
        WM_DESTROY => {
            PostQuitMessage(0);
            LRESULT(0)
        }
        _ => DefWindowProcW(hwnd, msg, wp, lp),
    }
}

// ---------------------------------------------------------------- điểm vào

/// Mở lần hai: đưa cửa sổ đang có lên trước.
fn focus_existing() {
    unsafe {
        if let Ok(h) = FindWindowW(CLASS, None) {
            if IsIconic(h).as_bool() {
                let _ = ShowWindow(h, SW_RESTORE);
            }
            let _ = SetForegroundWindow(h);
        }
    }
}

/// Vùng làm việc và DPI của màn hình chính.
fn primary_monitor() -> (RECT, f32) {
    unsafe {
        let mon = MonitorFromPoint(POINT { x: 0, y: 0 }, MONITOR_DEFAULTTOPRIMARY);
        let mut mi = MONITORINFO {
            cbSize: std::mem::size_of::<MONITORINFO>() as u32,
            ..Default::default()
        };
        let _ = GetMonitorInfoW(mon, &mut mi);
        let (mut dx, mut dy) = (96u32, 96u32);
        let _ = GetDpiForMonitor(mon, MDT_EFFECTIVE_DPI, &mut dx, &mut dy);
        (mi.rcWork, (dx as f32 / 96.0).max(1.0))
    }
}

pub fn run(start: GuiStart) -> ExitCode {
    let mutex = unsafe { CreateMutexW(None, false, w!(r"Local\OffTab.Setup.UI")) };
    let already = unsafe { GetLastError() } == ERROR_ALREADY_EXISTS;
    if already {
        focus_existing();
        if let Ok(h) = mutex {
            unsafe {
                let _ = CloseHandle(h);
            }
        }
        return ExitCode::SUCCESS;
    }

    let bin: PathBuf = Paths::real().map(|p| p.bin).unwrap_or_default();
    let state = read_machine_state(&Reg::real(), &bin);
    let payload_ok = payload::embedded().is_complete();
    let model = Model::new(state, env!("CARGO_PKG_VERSION"), start, payload_ok);

    let code = match open_window(model) {
        Some(worker) => {
            message_loop();
            // Bỏ trạng thái (đóng kênh việc) rồi chờ luồng phụ làm xong việc đang dở.
            APP.with(|c| c.borrow_mut().take());
            let _ = worker.join();
            ExitCode::SUCCESS
        }
        None => ExitCode::FAILURE,
    };
    ui::text::shutdown();
    if let Ok(h) = mutex {
        unsafe {
            let _ = CloseHandle(h);
        }
    }
    code
}

fn message_loop() {
    let mut msg = MSG::default();
    unsafe {
        while GetMessageW(&mut msg, None, 0, 0).as_bool() {
            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    }
}

/// Tạo cửa sổ, trạng thái và luồng phụ; trả về luồng phụ để chờ khi thoát.
fn open_window(model: Model) -> Option<JoinHandle<()>> {
    let installed = model.state.installed.is_some();
    unsafe {
        let hinst = GetModuleHandleW(None).ok()?;
        let wc = WNDCLASSEXW {
            cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
            lpfnWndProc: Some(wndproc),
            hInstance: hinst.into(),
            hCursor: LoadCursorW(None, IDC_ARROW).unwrap_or_default(),
            lpszClassName: CLASS,
            ..Default::default()
        };
        if RegisterClassExW(&wc) == 0 {
            return None;
        }
        let (work, scale0) = primary_monitor();
        let (cw, ch) = client_size(scale0);
        // Không có WS_SYSMENU: có nó thì DWM vẽ thêm bộ nút ─ □ ✕ của hệ thống đè lên nút của ta
        // (khung đã mở rộng vào vùng client). Alt+F4 và "Đóng cửa sổ" ở thanh tác vụ vẫn chạy.
        let style = WS_OVERLAPPED | WS_CAPTION | WS_MINIMIZEBOX;
        let hwnd = CreateWindowExW(
            WINDOW_EX_STYLE(0),
            CLASS,
            w!("OffTab"),
            style,
            work.left,
            work.top,
            cw,
            ch,
            None,
            None,
            Some(hinst.into()),
            None,
        )
        .ok()?;
        let dpi = GetDpiForWindow(hwnd);
        let scale = if dpi >= 96 { dpi as f32 / 96.0 } else { scale0 };
        let dark = theme::system_dark();
        let mica = gfx::style_app_window_mica(hwnd, dark);
        let _ = SetWindowPos(
            hwnd,
            None,
            0,
            0,
            0,
            0,
            SWP_FRAMECHANGED | SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE,
        );
        fit_client(hwnd, scale, Some(work));

        let inbox: Inbox = Arc::new(Mutex::new(VecDeque::new()));
        let (tx, rx) = channel();
        let out = Outbox {
            hwnd: hwnd.0 as isize,
            inbox: Arc::clone(&inbox),
        };
        let worker = std::thread::Builder::new()
            .name("offtab-setup-worker".into())
            .spawn(move || worker(rx, out))
            .ok()?;
        if installed {
            // Dọn các file `.old-*` của lần cập nhật trước (spec §5.4 bước 3).
            let _ = tx.send(Job::Sweep);
        }
        let mut app = App {
            hwnd,
            rects: layout(&model, scale),
            model,
            hover: None,
            pressed: None,
            mouse: None,
            tracking: false,
            dark,
            pal: theme::palette(dark),
            accent: theme::accent(dark),
            scale,
            mica,
            canvas: Canvas::default(),
            dirty: true,
            jobs: Some(tx),
            inbox,
            icons: Vec::new(),
        };
        app.load_icons();
        APP.with(|c| *c.borrow_mut() = Some(app));
        let _ = ShowWindow(hwnd, SW_SHOW);
        Some(worker)
    }
}

impl Drop for App {
    fn drop(&mut self) {
        self.jobs = None;
        for icon in self.icons.drain(..) {
            unsafe {
                let _ = DestroyIcon(icon);
            }
        }
    }
}
