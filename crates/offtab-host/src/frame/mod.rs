use std::cell::RefCell;
use std::collections::VecDeque;
use std::ffi::c_void;
use std::rc::Rc;
use std::sync::atomic::{AtomicIsize, Ordering};
use std::sync::Once;
use std::time::Instant;

use offtab_core::app::AppKind;
use offtab_core::layout::{self, Hit, Rect, TabSlide};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, RECT, WPARAM};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, ClientToScreen, CombineRgn, CreateRectRgn, DeleteObject, EndPaint, GetMonitorInfoW,
    InvalidateRect, MonitorFromWindow, ScreenToClient, SetWindowRgn, HBRUSH, MONITORINFO,
    MONITOR_DEFAULTTONEAREST, PAINTSTRUCT, RGN_DIFF,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::HiDpi::GetDpiForWindow;
use windows::Win32::UI::Input::KeyboardAndMouse::{
    GetAsyncKeyState, GetCapture, ReleaseCapture, SetCapture, TrackMouseEvent, TME_LEAVE,
    TME_NONCLIENT, TRACKMOUSEEVENT, VK_ESCAPE,
};
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, CreatePopupMenu, CreateWindowExW, DefWindowProcW, DestroyMenu, DestroyWindow,
    GetAncestor, GetClassNameW, GetClientRect, GetCursorPos, GetForegroundWindow,
    GetWindowLongPtrW, GetWindowRect, GetWindowThreadProcessId, IsIconic, IsWindow,
    IsWindowVisible, IsZoomed, KillTimer, LoadCursorW, PostMessageW, RegisterClassExW,
    SendMessageW, SetForegroundWindow, SetTimer, SetWindowLongPtrW, SetWindowPos, ShowWindow,
    TrackPopupMenu, WindowFromPoint, CREATESTRUCTW, CS_DBLCLKS, CS_HREDRAW, CS_VREDRAW, GA_ROOT,
    GWLP_USERDATA, HTCAPTION, HTCLOSE, HTMAXBUTTON, HTMINBUTTON, HWND_TOP, IDC_ARROW,
    MA_NOACTIVATE, MF_GRAYED, MF_SEPARATOR, MF_STRING, NCCALCSIZE_PARAMS, SIZE_MAXIMIZED,
    SIZE_MINIMIZED, SIZE_RESTORED, SWP_ASYNCWINDOWPOS, SWP_FRAMECHANGED, SWP_NOACTIVATE,
    SWP_NOMOVE, SWP_NOSIZE, SWP_NOZORDER, SW_HIDE, SW_RESTORE, SW_SHOWMAXIMIZED, SW_SHOWNA,
    SW_SHOWNOACTIVATE, TPM_NONOTIFY, TPM_RETURNCMD, TPM_RIGHTBUTTON, WINDOWPOS, WM_ACTIVATE,
    WM_CAPTURECHANGED, WM_CLOSE, WM_DISPLAYCHANGE, WM_DPICHANGED, WM_ENTERSIZEMOVE, WM_ERASEBKGND,
    WM_EXITSIZEMOVE, WM_LBUTTONDOWN, WM_LBUTTONUP, WM_MBUTTONDOWN, WM_MOUSEACTIVATE, WM_MOUSEMOVE,
    WM_MOUSEWHEEL, WM_MOVING, WM_NCACTIVATE, WM_NCCALCSIZE, WM_NCCREATE, WM_NCDESTROY,
    WM_NCHITTEST, WM_NCLBUTTONDBLCLK, WM_NCLBUTTONDOWN, WM_NCMOUSELEAVE, WM_NCMOUSEMOVE,
    WM_NCRBUTTONUP, WM_PAINT, WM_RBUTTONUP, WM_SETTINGCHANGE, WM_SIZE, WM_TIMER,
    WM_WINDOWPOSCHANGED, WNDCLASSEXW, WS_CLIPCHILDREN, WS_EX_APPWINDOW, WS_EX_NOACTIVATE,
    WS_EX_TOOLWINDOW, WS_OVERLAPPEDWINDOW,
};

use crate::preview::{PreviewCard, TabPreview};
use crate::render::{TabStripRenderer, ThemeMode};

/// `WM_MOUSELEAVE` from `winuser.h` (delivered after `TrackMouseEvent(TME_LEAVE)`).
mod clicks;
mod doc_sync;
mod group_move;
mod input;
mod wndproc;

use clicks::*;
use doc_sync::*;
use group_move::*;
use input::*;
use wndproc::*;

pub use clicks::note_foreground;

const WM_MOUSELEAVE: u32 = 0x02A3;
const CMD_DETACH: u32 = 1;
const CMD_MERGE_ALL: u32 = 3;
const TIMER_TOOLTIP: usize = 1;
/// Frame tick of the sliding-tab animation.
const TIMER_SLIDE: usize = 2;
const SLIDE_FRAME_MS: u32 = 16;
const TOOLTIP_DELAY_MS: u32 = 450;
/// Delay before the hover card follows the mouse to the next tab while it is showing.
const TOOLTIP_SWAP_DELAY_MS: u32 = 30;

/// User action translated from a mouse click, drag, or tab context menu in the tab strip.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum FrameMsg {
    SelectTab(usize),
    CloseTab(usize),
    NewTab,
    Minimize,
    ToggleMaximize,
    CloseGroup,
    Detach(usize),
    /// Bring every other group of this app, and any stray window of it, into this group.
    MergeAll,
    ReorderTab {
        from: usize,
        to: usize,
    },
    FinishTabDrag,
    BeginTearOff {
        index: usize,
        screen_x: i32,
        screen_y: i32,
    },
    /// The cursor moved while a torn-off group follows it (screen coordinates).
    TearOffMoved {
        screen_x: i32,
        screen_y: i32,
    },
    /// The torn-off group was let go at this screen point (`drop`: on a strip there, if any),
    /// or the drag was cut short by a lost capture (`drop: false`: it stays where it is).
    EndTearOff {
        screen_x: i32,
        screen_y: i32,
        drop: bool,
    },
    /// The strip was moved by its empty area and let go on strip window `target` of the
    /// same app: the whole group joins that strip's group at `slot`.
    DropGroupOn {
        target: HWND,
        slot: usize,
    },
}

/// A group frame following the cursor (a torn-off tab's new group, or this group itself).
#[derive(Clone, Copy, Debug)]
struct TearOffDrag {
    hwnd: HWND,
    grab_x: i32,
    grab_y: i32,
    /// The cursor point last reported, so a still cursor isn't reported again.
    last: Option<(i32, i32)>,
}

#[derive(Clone, Copy, Debug)]
struct TabDrag {
    index: usize,
    start_x: i32,
    start_y: i32,
    /// Cursor x minus the dragged tab's left edge, so the tab stays under the same spot.
    grab_dx: i32,
    active: bool,
    tear_off: Option<TearOffDrag>,
    tear_off_requested: bool,
}

struct ViewState {
    titles: Vec<String>,
    previews: Vec<TabPreview>,
    /// The app has other groups to fold into this one ("merge all" enabled).
    can_merge: bool,
    active: Option<usize>,
    active_doc: Option<HWND>,
    attached_docs: Vec<HWND>,
    scroll_x: i32,
    hover: Hit,
    drop_indicator: Option<usize>,
    /// Tabs gliding to their slots while one is dragged (and the dropped one settling).
    slide: TabSlide,
    /// When the slide timer last ticked; `None` while it is stopped.
    slide_tick: Option<Instant>,
    /// Tab painted above the others: the dragged one, until it has settled.
    raised: Option<usize>,
    tooltip_tab: Option<usize>,
    pressed_hit: Option<Hit>,
    drag_tab: Option<TabDrag>,
    tracking_leave: bool,
    tracking_nc_leave: bool,
    was_minimized: bool,
    in_size_move: bool,
    /// Set when the empty strip is pressed, cleared once Windows' move loop ended (a real
    /// move): on release, a press that did not move the group still focuses its document.
    caption_click_pending: bool,
    /// While the strip is moved by its empty area: the other strip showing the drop slot.
    group_drop: Option<HWND>,
    suppress_doc_sync: bool,
    last_doc_rect: Option<(isize, Rect)>,
    last_rgn_key: Option<(i32, i32, i32, i32, i32, i32)>,
    /// Office window to hand the foreground back to on button-up, for strip clicks that
    /// must not leave keyboard focus on the strip (see `WM_LBUTTONDOWN`).
    refocus_on_up: Option<HWND>,
}

struct FrameInner {
    hollow_body: bool,
    view: RefCell<ViewState>,
    renderer: RefCell<Option<TabStripRenderer>>,
    tooltip: RefCell<PreviewCard>,
    queue: RefCell<VecDeque<FrameMsg>>,
}

/// Top-level tab strip frame window for one Office application.
pub struct Frame {
    hwnd: HWND,
    inner: Rc<FrameInner>,
}

impl Frame {
    pub fn create(app: AppKind) -> windows::core::Result<Frame> {
        Self::create_with_mode(app, true)
    }

    pub fn create_with_mode(app: AppKind, hollow_body: bool) -> windows::core::Result<Frame> {
        register_class(app)?;

        let inner = Rc::new(FrameInner {
            hollow_body,
            view: RefCell::new(ViewState {
                titles: Vec::new(),
                previews: Vec::new(),
                can_merge: false,
                active: None,
                active_doc: None,
                attached_docs: Vec::new(),
                scroll_x: 0,
                hover: Hit::Nothing,
                drop_indicator: None,
                slide: TabSlide::default(),
                slide_tick: None,
                raised: None,
                tooltip_tab: None,
                pressed_hit: None,
                drag_tab: None,
                tracking_leave: false,
                tracking_nc_leave: false,
                was_minimized: false,
                in_size_move: false,
                caption_click_pending: false,
                group_drop: None,
                suppress_doc_sync: false,
                last_doc_rect: None,
                last_rgn_key: None,
                refocus_on_up: None,
            }),
            renderer: RefCell::new(None),
            tooltip: RefCell::new(PreviewCard::new()),
            queue: RefCell::new(VecDeque::new()),
        });

        let class_wide = to_wide(window_class_name(app));
        let title_wide = to_wide(app.display_name());
        // SAFETY: `GetModuleHandleW(None)` returns the current executable's HMODULE.
        let hinstance = unsafe { GetModuleHandleW(None)? };

        let raw_inner = Rc::into_raw(Rc::clone(&inner));
        // Use WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN and strip the OS non-client chrome via
        // WM_NCCALCSIZE for drag/resize/maximize. In hollow host mode, use WS_EX_TOOLWINDOW so
        // `Frame` never creates a duplicate taskbar/dock button — the active Office document
        // itself owns the single taskbar/dock entry under the real pinned Word/Excel/PPT icon.
        // WS_EX_NOACTIVATE: a click never makes a strip the foreground window. All strips
        // share one thread, and a click that activates this thread raises whichever strip is
        // its active window — another app's strip, which then took the click ("+" on Excel
        // opened a Word document). The Office document keeps the focus; capture for tab drags
        // still works while the button is held.
        let ex_style = if hollow_body {
            WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE
        } else {
            WS_EX_APPWINDOW
        };
        // SAFETY: class is registered above; `raw_inner` is stored in GWLP_USERDATA in WM_NCCREATE
        // and reclaimed in WM_NCDESTROY.
        let hwnd = unsafe {
            CreateWindowExW(
                ex_style,
                PCWSTR(class_wide.as_ptr()),
                PCWSTR(title_wide.as_ptr()),
                WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN,
                160,
                120,
                900,
                220,
                None,
                None,
                Some(hinstance.into()),
                Some(raw_inner as *const c_void),
            )
        };
        let hwnd = match hwnd {
            Ok(h) => h,
            Err(e) => {
                // Creation failed before WM_NCDESTROY could reclaim the Rc.
                // SAFETY: `raw_inner` was created with `Rc::into_raw` above and not reclaimed.
                unsafe { drop(Rc::from_raw(raw_inner)) };
                return Err(e);
            }
        };

        let renderer = TabStripRenderer::new(app)?;
        crate::trace::log(format_args!(
            "frame {:?} theme {:?}",
            hwnd.0,
            renderer.theme()
        ));
        *inner.renderer.borrow_mut() = Some(renderer);

        // Force WM_NCCALCSIZE so the non-client frame is removed before first paint.
        // SAFETY: live window handle; SWP_FRAMECHANGED only recomputes the frame geometry.
        let _ = unsafe {
            SetWindowPos(
                hwnd,
                None,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_FRAMECHANGED,
            )
        };
        update_window_region(hwnd, &inner);

        Ok(Frame { hwnd, inner })
    }

    pub fn hwnd(&self) -> HWND {
        self.hwnd
    }

    pub fn dpi(&self) -> u32 {
        window_dpi(self.hwnd)
    }

    pub fn is_maximized(&self) -> bool {
        // SAFETY: read-only maximized state query on live handle.
        unsafe { IsZoomed(self.hwnd).as_bool() }
    }

    pub fn is_in_size_move(&self) -> bool {
        self.inner.view.borrow().in_size_move
    }

    pub fn rect(&self) -> Option<Rect> {
        client_rect_screen(self.hwnd)
    }

    pub fn document_rect(&self) -> Option<Rect> {
        // SAFETY: read-only iconic check; minimized frames report (-32000, -32000).
        if unsafe { IsIconic(self.hwnd).as_bool() } {
            return None;
        }
        let client = self.rect()?;
        if !is_valid_frame_rect(client) {
            return None;
        }
        let dpi = self.dpi();
        let border = frame_border_px(self.hwnd, self.inner.hollow_body, dpi);
        Some(layout::document_rect_with_border(client, dpi, border))
    }

    /// Returns `true` when the tab group is currently minimized (either `Frame` itself is
    /// iconic or hidden while the active Office document is minimized on the taskbar/dock).
    pub fn is_minimized_group(&self) -> bool {
        self.inner.view.borrow().was_minimized
            || unsafe { IsIconic(self.hwnd).as_bool() }
            || !unsafe { IsWindowVisible(self.hwnd).as_bool() }
    }

    /// Hides the tab strip and every inactive attached Office window synchronously when
    /// minimizing the group. The active Office window is minimized separately (`SC_MINIMIZE`)
    /// so it remains the single taskbar/dock preview (Chrome-style) without Windows bouncing
    /// focus to `Frame` or an inactive tab behind it.
    pub fn hide_for_minimize(&self) {
        let inactive_docs: Vec<HWND> = {
            let mut v = self.inner.view.borrow_mut();
            v.was_minimized = true;
            v.attached_docs
                .iter()
                .copied()
                .filter(|&h| Some(h) != v.active_doc)
                .collect()
        };
        // SAFETY: hide the strip first (preserving maximized state) so focus cannot fall back to it.
        let _ = unsafe { ShowWindow(self.hwnd, SW_HIDE) };
        for doc in inactive_docs {
            // SAFETY: synchronous SWP_HIDEWINDOW ensures inactive tabs are invisible before
            // active_doc minimizes without sending WM_SHOWWINDOW(FALSE) to Excel's NetUI chrome.
            unsafe {
                // Cloaked tabs are already invisible and off the taskbar: keep them rendered.
                if IsWindow(Some(doc)).as_bool()
                    && IsWindowVisible(doc).as_bool()
                    && !crate::cloak::is_cloaked(doc)
                {
                    crate::win::window::hide_window_pos(doc);
                }
            }
        }
    }

    /// Restores the frame if it is currently minimized (`IsIconic`) or hidden for minimize.
    /// When `restore_active_doc` is `false`, suppresses `WM_SIZE` / `WM_WINDOWPOSCHANGED` from
    /// touching the previous `active_doc` because the caller is about to adopt or switch tabs
    /// and call `sync_group`.
    pub fn restore_if_minimized(&self, restore_active_doc: bool) -> bool {
        // SAFETY: read-only state checks on live frame handle.
        let iconic = unsafe { IsIconic(self.hwnd).as_bool() };
        let hidden_min = self.inner.view.borrow().was_minimized
            || !unsafe { IsWindowVisible(self.hwnd).as_bool() };
        if !iconic && !hidden_min {
            return false;
        }
        {
            let mut v = self.inner.view.borrow_mut();
            v.was_minimized = false;
            v.last_doc_rect = None;
            if !restore_active_doc {
                v.suppress_doc_sync = true;
            }
        }
        // SAFETY: live window handle; SW_SHOWNA preserves maximized state without stealing focus.
        let _ = unsafe {
            if iconic {
                ShowWindow(self.hwnd, SW_RESTORE)
            } else {
                ShowWindow(self.hwnd, SW_SHOWNA)
            }
        };
        if !restore_active_doc {
            self.inner.view.borrow_mut().suppress_doc_sync = false;
        }
        update_window_region(self.hwnd, &self.inner);
        invalidate_strip(self.hwnd, self.inner.hollow_body);
        true
    }

    pub fn set_geometry(&self, r: Rect) {
        let w = r.width().max(1);
        let h = r.height().max(1);
        // SAFETY: live window handle; plain position/size update.
        let _ = unsafe {
            SetWindowPos(
                self.hwnd,
                None,
                r.left,
                r.top,
                w,
                h,
                SWP_NOZORDER | SWP_NOACTIVATE,
            )
        };
        update_window_region(self.hwnd, &self.inner);
    }

    /// The (restored) group rect that puts the strip right above `doc` and the border around it.
    pub fn group_rect_around_document(&self, doc: Rect) -> Rect {
        let dpi = self.dpi();
        let border = if self.inner.hollow_body {
            layout::scale(layout::FRAME_BORDER_DIP, dpi)
        } else {
            0
        };
        layout::group_rect_around_document(doc, dpi, border)
    }

    /// Moves the whole group to `group` (un-maximizing it first) because the user or Windows
    /// Snap moved the Office document itself. With `keep_doc` the document is left exactly where
    /// it is: it is mid-drag in its own move / size loop, and repositioning it would fight the
    /// user. Otherwise the document (and the cloaked tabs) are fitted below the strip.
    pub fn move_group_to(&self, group: Rect, keep_doc: bool) {
        let size_before = window_size(self.hwnd);
        self.inner.view.borrow_mut().suppress_doc_sync = true;
        // SAFETY: live frame handle; SW_SHOWNOACTIVATE restores a maximized frame in place
        // without activating it (the Office document keeps focus).
        if unsafe { IsZoomed(self.hwnd).as_bool() } {
            let _ = unsafe { ShowWindow(self.hwnd, SW_SHOWNOACTIVATE) };
        }
        self.set_geometry(group);
        let doc_rect = self.document_rect();
        {
            let mut v = self.inner.view.borrow_mut();
            v.suppress_doc_sync = false;
            if keep_doc {
                // The document already sits there: keep a later plain sync from moving it.
                v.last_doc_rect = v.active_doc.zip(doc_rect).map(|(d, r)| (d.0 as isize, r));
            }
        }
        if !keep_doc {
            sync_active_doc_for(self.hwnd, &self.inner, None, true);
        }
        // A plain move keeps what is drawn (DWM moves the pixels): repainting the strip on
        // every mouse move of a document drag is wasted work. A new size re-lays it out.
        if window_size(self.hwnd) != size_before {
            invalidate_frame(self.hwnd, self.inner.hollow_body);
        }
    }

    pub fn set_tabs(&self, titles: Vec<String>, active: Option<usize>) {
        let (w, _) = client_size(self.hwnd);
        let dpi = window_dpi(self.hwnd);
        let mut view = self.inner.view.borrow_mut();
        let active_or_count_changed = view.active != active || view.titles.len() != titles.len();
        if view.previews.len() != titles.len() {
            view.previews = titles
                .iter()
                .map(|t| TabPreview {
                    title: t.clone(),
                    ..TabPreview::default()
                })
                .collect();
        }
        view.titles = titles;
        view.active = active;
        let count = view.titles.len();
        view.slide.sync_len(count);
        if view.raised.is_some_and(|r| r >= count) {
            view.raised = None;
        }
        if w > 0 {
            let sl = layout::strip_layout(w, view.titles.len(), dpi, view.scroll_x);
            view.scroll_x = sl.scroll_x;
            if active_or_count_changed {
                if let Some(active_idx) = active {
                    view.scroll_x = layout::ensure_tab_visible(
                        w,
                        view.titles.len(),
                        dpi,
                        view.scroll_x,
                        active_idx,
                    );
                }
            }
        }
    }

    /// Sets what each tab's hover card shows (name, location, window to thumbnail),
    /// in strip order.
    pub fn set_previews(&self, previews: Vec<TabPreview>) {
        self.inner.view.borrow_mut().previews = previews;
    }

    /// Whether the app has other groups this one can fold in (enables "merge all").
    pub fn set_can_merge(&self, can_merge: bool) {
        self.inner.view.borrow_mut().can_merge = can_merge;
    }

    #[cfg(test)]
    pub fn can_merge(&self) -> bool {
        self.inner.view.borrow().can_merge
    }

    /// Associates the active Office window and every attached Office window in this group
    /// without moving them immediately (caller positions/activates the active tab explicitly).
    pub fn set_group_docs(&self, active: Option<HWND>, attached: Vec<HWND>) {
        let mut view = self.inner.view.borrow_mut();
        view.active_doc = active;
        view.attached_docs = attached;
        view.last_doc_rect = None;
    }

    /// Associates the currently active Office document window without moving it immediately.
    pub fn set_active_doc_only(&self, doc: Option<HWND>) {
        let mut view = self.inner.view.borrow_mut();
        view.active_doc = doc;
        view.last_doc_rect = None;
    }

    /// Associates the currently active Office document window so `WM_WINDOWPOSCHANGED`
    /// keeps it positioned snugly inside the frame's hollow cutout.
    pub fn set_active_doc(&self, doc: Option<HWND>) {
        self.set_active_doc_only(doc);
        sync_active_doc_for(self.hwnd, &self.inner, None, true);
    }

    pub fn show(&self) {
        // SAFETY: live window handle. SW_SHOWNA: the Office document keeps the focus, and the
        // strip does not become its thread's active window (which would make the first click
        // on it skip WM_MOUSEACTIVATE and steal the foreground).
        let _ = unsafe { ShowWindow(self.hwnd, SW_SHOWNA) };
        update_window_region(self.hwnd, &self.inner);
        self.redraw();
    }

    pub fn show_maximized(&self) {
        // SAFETY: live window handle; starts directly maximized on monitor work area.
        let _ = unsafe { ShowWindow(self.hwnd, SW_SHOWMAXIMIZED) };
        update_window_region(self.hwnd, &self.inner);
        self.redraw();
    }

    pub fn hide(&self) {
        // SAFETY: live window handle; hides the strip temporarily (e.g. PowerPoint slideshow).
        let _ = unsafe { ShowWindow(self.hwnd, SW_HIDE) };
    }

    pub fn redraw(&self) {
        invalidate_strip(self.hwnd, self.inner.hollow_body);
    }

    pub fn has_pending_msgs(&self) -> bool {
        !self.inner.queue.borrow().is_empty()
    }

    pub fn drain_msgs(&self) -> Vec<FrameMsg> {
        self.inner.queue.borrow_mut().drain(..).collect()
    }

    pub fn is_dragging_tab(&self) -> bool {
        self.inner.view.borrow().drag_tab.is_some()
    }

    /// Makes the group frame `frame_to_move` follow the cursor for the rest of this strip's
    /// tab drag, `(grab_x, grab_y)` from its window's top-left corner. Returns `false` if the
    /// user already released the mouse button before `App` processed `BeginTearOff`.
    pub fn attach_tear_off_drag(&self, frame_to_move: HWND, grab_x: i32, grab_y: i32) -> bool {
        let hwnd = frame_to_move;
        let mut v = self.inner.view.borrow_mut();
        if let Some(ref mut drag) = v.drag_tab {
            drag.tear_off = Some(TearOffDrag {
                hwnd,
                grab_x,
                grab_y,
                last: None,
            });
            true
        } else {
            false
        }
    }

    /// Shows or hides the vertical accent drop indicator on the tab strip (for drag-to-reattach).
    pub fn set_drop_indicator(&self, slot: Option<usize>) {
        set_drop_slot(self.hwnd, &self.inner, slot);
    }

    /// Tab count and horizontal scroll offset of the strip (to find drop slots on it).
    pub fn strip_metrics(&self) -> (usize, i32) {
        let v = self.inner.view.borrow();
        (v.titles.len(), v.scroll_x)
    }
}

impl Drop for Frame {
    fn drop(&mut self) {
        // SAFETY: only destroys the window if still alive; WM_NCDESTROY reclaims wndproc's Rc.
        unsafe {
            if IsWindow(Some(self.hwnd)).as_bool() {
                let _ = DestroyWindow(self.hwnd);
            }
        }
    }
}

pub(crate) fn window_class_name(app: AppKind) -> &'static str {
    match app {
        AppKind::Word => "OffTabFrameWord",
        AppKind::Excel => "OffTabFrameExcel",
        AppKind::PowerPoint => "OffTabFramePpt",
    }
}

/// Rejects Windows' minimized `(-32000, -32000)` sentinel and tiny non-client states while
/// accepting negative coordinates on left/top secondary monitors.
pub(crate) fn is_valid_frame_rect(r: Rect) -> bool {
    r.left > -20_000 && r.top > -20_000 && r.width() >= 200 && r.height() >= 100
}

fn register_class(app: AppKind) -> windows::core::Result<()> {
    static WORD_ONCE: Once = Once::new();
    static EXCEL_ONCE: Once = Once::new();
    static PPT_ONCE: Once = Once::new();

    let once = match app {
        AppKind::Word => &WORD_ONCE,
        AppKind::Excel => &EXCEL_ONCE,
        AppKind::PowerPoint => &PPT_ONCE,
    };

    let mut reg_err: Option<windows::core::Error> = None;
    once.call_once(|| {
        let class_wide = to_wide(window_class_name(app));
        // SAFETY: registering a process-wide window class once per AppKind.
        let res = unsafe {
            let hinstance = match GetModuleHandleW(None) {
                Ok(h) => h,
                Err(e) => {
                    reg_err = Some(e);
                    return;
                }
            };
            let cursor = LoadCursorW(None, IDC_ARROW).unwrap_or_default();
            let wc = WNDCLASSEXW {
                cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
                style: CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS,
                lpfnWndProc: Some(wndproc),
                hInstance: hinstance.into(),
                hCursor: cursor,
                hbrBackground: HBRUSH(std::ptr::null_mut()),
                lpszClassName: PCWSTR(class_wide.as_ptr()),
                ..Default::default()
            };
            if RegisterClassExW(&wc) == 0 {
                Err(windows::core::Error::from_thread())
            } else {
                Ok(())
            }
        };
        if let Err(e) = res {
            reg_err = Some(e);
        }
    });

    match reg_err {
        Some(e) => Err(e),
        None => Ok(()),
    }
}

fn window_dpi(hwnd: HWND) -> u32 {
    // SAFETY: read-only DPI query; returns 0 on error.
    let dpi = unsafe { GetDpiForWindow(hwnd) };
    if dpi == 0 {
        96
    } else {
        dpi
    }
}

/// Outer size of `hwnd` (including a maximized frame's off-screen edges).
fn window_size(hwnd: HWND) -> Option<(i32, i32)> {
    let mut rc = RECT::default();
    // SAFETY: valid out-pointer for a read-only query on a window handle.
    unsafe { GetWindowRect(hwnd, &mut rc) }.ok()?;
    Some((rc.right - rc.left, rc.bottom - rc.top))
}

fn client_size(hwnd: HWND) -> (i32, i32) {
    let mut rc = RECT::default();
    // SAFETY: valid out-pointer.
    if unsafe { GetClientRect(hwnd, &mut rc) }.is_ok() {
        (rc.right - rc.left, rc.bottom - rc.top)
    } else {
        (0, 0)
    }
}

#[cfg(test)]
thread_local! {
    // Where unit tests pretend the cursor is: the real one moves with whoever uses the PC.
    pub(super) static TEST_CURSOR: std::cell::Cell<Option<(i32, i32)>> =
        const { std::cell::Cell::new(None) };
}

/// The cursor's screen position, or client point `(x, y)` of `hwnd` mapped to the screen
/// when the cursor position cannot be read.
fn cursor_screen(hwnd: HWND, x: i32, y: i32) -> (i32, i32) {
    #[cfg(test)]
    if let Some(p) = TEST_CURSOR.with(std::cell::Cell::get) {
        return p;
    }
    let mut pt = POINT { x, y };
    // SAFETY: plain cursor query; the fallback maps a point of this live window.
    unsafe {
        if GetCursorPos(&mut pt).is_err() {
            pt = POINT { x, y };
            let _ = ClientToScreen(hwnd, &mut pt);
        }
    }
    (pt.x, pt.y)
}

/// Screen-space bounds of the frame's client area. Because `WM_NCCALCSIZE` makes the
/// client area cover the entire window when normal and `mi.rcWork` when maximized, this
/// is exact in both states (avoiding Windows' 8px hidden maximized border inflation).
pub(crate) fn client_rect_screen(hwnd: HWND) -> Option<Rect> {
    let mut rc = RECT::default();
    // SAFETY: valid out-pointer for this live frame handle.
    unsafe { GetClientRect(hwnd, &mut rc) }.ok()?;
    let mut tl = POINT {
        x: rc.left,
        y: rc.top,
    };
    let mut br = POINT {
        x: rc.right,
        y: rc.bottom,
    };
    // SAFETY: converts client-space corners to screen coordinates.
    if !unsafe { ClientToScreen(hwnd, &mut tl).as_bool() }
        || !unsafe { ClientToScreen(hwnd, &mut br).as_bool() }
    {
        return None;
    }
    Some(Rect {
        left: tl.x,
        top: tl.y,
        right: br.x,
        bottom: br.y,
    })
}

/// Maximized frames sit 100% edge-to-edge (`0px` border). Restored frames use
/// `FRAME_BORDER_DIP` on left/right/bottom (none: the document's own resize frame does that job).
fn frame_border_px(hwnd: HWND, hollow_body: bool, dpi: u32) -> i32 {
    if !hollow_body || unsafe { IsZoomed(hwnd).as_bool() } {
        0
    } else {
        layout::scale(layout::FRAME_BORDER_DIP, dpi)
    }
}

/// Invalidates the full frame when restored (so side/bottom resize borders repaint cleanly),
/// or strictly the top strip when maximized.
fn invalidate_frame(hwnd: HWND, hollow_body: bool) {
    if hollow_body && !unsafe { IsZoomed(hwnd).as_bool() } {
        let _ = unsafe { InvalidateRect(Some(hwnd), None, false) };
    } else {
        invalidate_strip(hwnd, hollow_body);
    }
}

/// Starts (or keeps running) the sliding-tab animation timer of `hwnd`.
fn start_slide_timer(hwnd: HWND, inner: &FrameInner) {
    let mut v = inner.view.borrow_mut();
    if v.slide_tick.is_none() {
        v.slide_tick = Some(Instant::now());
        // SAFETY: periodic animation timer on this live frame; killed once tabs settle.
        let _ = unsafe { SetTimer(Some(hwnd), TIMER_SLIDE, SLIDE_FRAME_MS, None) };
    }
}

/// Moves strip position `from` to `to` in the view (titles, states, previews, active).
fn reorder_view(view: &mut ViewState, from: usize, to: usize) {
    let len = view.titles.len();
    if from >= len || to >= len || from == to {
        return;
    }
    fn shift<T>(v: &mut Vec<T>, from: usize, to: usize) {
        if from < v.len() && to < v.len() {
            let item = v.remove(from);
            v.insert(to, item);
        }
    }
    shift(&mut view.titles, from, to);
    shift(&mut view.previews, from, to);
    view.active = view.active.map(|a| moved_index(a, from, to));
}

/// Where position `i` ends up after the item at `from` moved to `to`.
fn moved_index(i: usize, from: usize, to: usize) -> usize {
    if i == from {
        to
    } else if from < to && i > from && i <= to {
        i - 1
    } else if to < from && i >= to && i < from {
        i + 1
    } else {
        i
    }
}

fn invalidate_strip(hwnd: HWND, hollow_body: bool) {
    if !hollow_body {
        let _ = unsafe { InvalidateRect(Some(hwnd), None, false) };
        return;
    }
    let (w, h) = client_size(hwnd);
    if w <= 0 || h <= 0 {
        return;
    }
    let strip_h = layout::scale(layout::STRIP_HEIGHT_DIP, window_dpi(hwnd)).min(h);
    let rc = RECT {
        left: 0,
        top: 0,
        right: w,
        bottom: strip_h,
    };
    // SAFETY: live window handle; invalidating only the strip avoids touching borders unnecessarily.
    let _ = unsafe { InvalidateRect(Some(hwnd), Some(&rc), false) };
}

fn lparam_xy(lparam: LPARAM) -> (i32, i32) {
    let x = (lparam.0 & 0xFFFF) as i16 as i32;
    let y = ((lparam.0 >> 16) & 0xFFFF) as i16 as i32;
    (x, y)
}

fn to_wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

fn get_inner<'a>(hwnd: HWND) -> Option<&'a FrameInner> {
    // SAFETY: pointer was stored via `Rc::into_raw` in WM_NCCREATE and cleared in WM_NCDESTROY.
    let ptr = unsafe { GetWindowLongPtrW(hwnd, GWLP_USERDATA) } as usize as *const FrameInner;
    if ptr.is_null() {
        None
    } else {
        // SAFETY: `FrameInner` stays alive until WM_NCDESTROY reclaims the raw Rc.
        Some(unsafe { &*ptr })
    }
}

#[cfg(test)]
mod tests;
