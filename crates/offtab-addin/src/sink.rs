//! In-process "cloak sink": a message-only window on its own thread that cloaks/uncloaks this
//! Office process's document windows on request from `offtab.exe`.
//!
//! Why: hiding an inactive Excel tab (`SWP_HIDEWINDOW`) makes Excel 365 rebuild its NetUI
//! Ribbon on every re-show, so each tab switch flashes a blank, see-through Ribbon for
//! 100–450ms. A DWM-cloaked window stays `WS_VISIBLE` and keeps its rendered surface, yet is
//! invisible and skipped by the taskbar and Alt+Tab, so uncloaking is instant. DWM only accepts
//! `DWMWA_CLOAK` from the owning process, hence this sink inside Office.
//!
//! Safety net: every window this process cloaked is uncloaked when the host process exits
//! (crash included), when the sink stops, and by `restore_current_process_windows`.

use std::ffi::c_void;
use std::sync::atomic::{AtomicU32, Ordering};
use std::sync::{mpsc, Mutex};
use std::thread::{self, JoinHandle};
use std::time::{Duration, Instant};

use offtab_core::app::AppKind;
use offtab_core::sink::{sink_window_title, SINK_CLASS, SINK_OK, WM_OFFTAB_CLOAK, WM_OFFTAB_HOST};
use offtab_core::style::{needs_restore, WindowStyles};
use windows::core::PCWSTR;
use windows::Win32::Foundation::{CloseHandle, HANDLE, HINSTANCE, HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::System::Threading::{
    GetCurrentProcessId, GetCurrentThreadId, OpenProcess, PROCESS_SYNCHRONIZE,
};
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, DispatchMessageW, GetAncestor, GetClassNameW,
    GetWindowLongPtrW, GetWindowThreadProcessId, IsWindow, MsgWaitForMultipleObjects, PeekMessageW,
    PostThreadMessageW, RegisterClassExW, TranslateMessage, UnregisterClassW, GA_ROOT, GWL_EXSTYLE,
    GWL_STYLE, HWND_MESSAGE, MSG, PM_REMOVE, QS_ALLINPUT, WINDOW_EX_STYLE, WINDOW_STYLE, WM_QUIT,
    WNDCLASSEXW,
};

use crate::office::{set_cloak, uncloak_all_process_windows};

/// Host process id learnt from the pipe `Welcome`; 0 while unknown.
static HOST_PID: AtomicU32 = AtomicU32::new(0);
/// Office app this process hosts (set once by `CloakSink::start`).
static SINK_APP: Mutex<Option<AppKind>> = Mutex::new(None);
/// Windows cloaked BEFORE the host adopted them (a new document painting its first frame).
/// Any that is still not caption-stripped (= not managed by the host) after
/// `PRE_CLOAK_LIMIT` is uncloaked by the sink itself.
static PRE_CLOAKED: Mutex<Vec<(isize, Instant)>> = Mutex::new(Vec::new());
const PRE_CLOAK_LIMIT: Duration = Duration::from_secs(3);

/// Records the host pid so the sink can uncloak everything the moment that process exits.
pub fn set_host_pid(pid: u32) {
    HOST_PID.store(pid, Ordering::SeqCst);
}

pub struct CloakSink {
    thread_id: u32,
    handle: Option<JoinHandle<()>>,
}

impl CloakSink {
    /// Starts the sink thread and waits until its window exists (or failed to be created).
    pub fn start(app: AppKind) -> Option<Self> {
        if let Ok(mut g) = SINK_APP.lock() {
            *g = Some(app);
        }
        let (ready_tx, ready_rx) = mpsc::channel::<Option<u32>>();
        let handle = thread::spawn(move || run_sink(app, ready_tx));
        match ready_rx.recv() {
            Ok(Some(thread_id)) => Some(Self {
                thread_id,
                handle: Some(handle),
            }),
            _ => {
                let _ = handle.join();
                None
            }
        }
    }

    pub fn shutdown(&mut self) {
        if let Some(handle) = self.handle.take() {
            // SAFETY: posting WM_QUIT to our own live sink thread.
            let _ = unsafe { PostThreadMessageW(self.thread_id, WM_QUIT, WPARAM(0), LPARAM(0)) };
            let _ = handle.join();
        }
    }
}

impl Drop for CloakSink {
    fn drop(&mut self) {
        self.shutdown();
    }
}

fn wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

fn sink_app() -> Option<AppKind> {
    SINK_APP.lock().ok().and_then(|g| *g)
}

fn run_sink(app: AppKind, ready: mpsc::Sender<Option<u32>>) {
    let class = wide(SINK_CLASS);
    let pid = unsafe { GetCurrentProcessId() };
    let title = wide(&sink_window_title(pid));
    let hinstance = HINSTANCE(crate::dll_hmodule() as *mut c_void);

    let wc = WNDCLASSEXW {
        cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
        lpfnWndProc: Some(sink_wndproc),
        hInstance: hinstance,
        lpszClassName: PCWSTR(class.as_ptr()),
        ..Default::default()
    };
    // SAFETY: `wc` and `class` outlive the call; a duplicate class registration just fails.
    let _ = unsafe { RegisterClassExW(&wc) };
    // SAFETY: message-only window owned by this thread; strings outlive the call.
    let hwnd = unsafe {
        CreateWindowExW(
            WINDOW_EX_STYLE(0),
            PCWSTR(class.as_ptr()),
            PCWSTR(title.as_ptr()),
            WINDOW_STYLE(0),
            0,
            0,
            0,
            0,
            Some(HWND_MESSAGE),
            None,
            Some(hinstance),
            None,
        )
    };
    let Ok(hwnd) = hwnd else {
        let _ = ready.send(None);
        return;
    };
    let _ = ready.send(Some(unsafe { GetCurrentThreadId() }));

    let mut host: Option<(u32, HANDLE)> = None;
    let mut dead_pid: u32 = 0;
    let mut msg = MSG::default();
    'outer: loop {
        let pid_now = HOST_PID.load(Ordering::SeqCst);
        if pid_now != 0 && pid_now != dead_pid && host.map(|(p, _)| p) != Some(pid_now) {
            if let Some((_, h)) = host.take() {
                let _ = unsafe { CloseHandle(h) };
            }
            // SAFETY: SYNCHRONIZE-only handle to wait on the host's exit.
            if let Ok(h) = unsafe { OpenProcess(PROCESS_SYNCHRONIZE, false, pid_now) } {
                host = Some((pid_now, h));
            }
        }
        expire_pre_cloaked(app);
        let wait_ms = if PRE_CLOAKED.lock().map(|g| g.is_empty()).unwrap_or(true) {
            500
        } else {
            200
        };
        let handles: Vec<HANDLE> = host.iter().map(|&(_, h)| h).collect();
        // SAFETY: waits on our own handles plus this thread's message queue.
        let r = unsafe {
            MsgWaitForMultipleObjects(
                if handles.is_empty() {
                    None
                } else {
                    Some(&handles)
                },
                false,
                wait_ms,
                QS_ALLINPUT,
            )
        };
        if !handles.is_empty() && r.0 == 0 {
            // Host exited (normally or by crashing): never leave a document invisible.
            uncloak_all_process_windows(app);
            if let Some((p, h)) = host.take() {
                dead_pid = p;
                let _ = unsafe { CloseHandle(h) };
            }
            continue;
        }
        // SAFETY: standard non-blocking message pump for this thread's queue.
        while unsafe { PeekMessageW(&mut msg, None, 0, 0, PM_REMOVE) }.as_bool() {
            if msg.message == WM_QUIT {
                break 'outer;
            }
            unsafe {
                let _ = TranslateMessage(&msg);
                DispatchMessageW(&msg);
            }
        }
    }

    uncloak_all_process_windows(app);
    if let Some((_, h)) = host.take() {
        let _ = unsafe { CloseHandle(h) };
    }
    // SAFETY: destroying our own window and class before the DLL can be unloaded, so no
    // window procedure pointer into this module outlives it.
    unsafe {
        let _ = DestroyWindow(hwnd);
        let _ = UnregisterClassW(PCWSTR(class.as_ptr()), Some(hinstance));
    }
}

/// Uncloaks pre-cloaked windows the host never adopted within `PRE_CLOAK_LIMIT`.
fn expire_pre_cloaked(app: AppKind) {
    let expired: Vec<isize> = {
        let Ok(mut g) = PRE_CLOAKED.lock() else {
            return;
        };
        let now = Instant::now();
        let (old, keep): (Vec<_>, Vec<_>) = g
            .drain(..)
            .partition(|&(_, at)| now.duration_since(at) >= PRE_CLOAK_LIMIT);
        *g = keep;
        old.into_iter().map(|(h, _)| h).collect()
    };
    for raw in expired {
        let h = HWND(raw as *mut c_void);
        if !is_cloakable(h, app) {
            // Never adopted (still has its caption): make it visible again.
            set_cloak(h, false);
        }
    }
}

fn forget_pre_cloaked(raw: isize) {
    if let Ok(mut g) = PRE_CLOAKED.lock() {
        g.retain(|&(h, _)| h != raw);
    }
}

/// `true` when `target` is a live top-level window of this process with this app's document
/// window class (adopted or not).
fn is_own_app_window(target: HWND, app: AppKind) -> bool {
    unsafe {
        if !IsWindow(Some(target)).as_bool() || GetAncestor(target, GA_ROOT) != target {
            return false;
        }
        let mut win_pid = 0u32;
        GetWindowThreadProcessId(target, Some(&mut win_pid));
        if win_pid != GetCurrentProcessId() {
            return false;
        }
        let mut buf = [0u16; 64];
        let len = GetClassNameW(target, &mut buf) as usize;
        String::from_utf16_lossy(&buf[..len]) == app.window_class()
    }
}

/// `true` when `target` is a live, OffTab-managed (caption-stripped) document window of
/// this process. Refusing anything else means a stray message can never hide a window
/// OffTab does not manage.
fn is_cloakable(target: HWND, app: AppKind) -> bool {
    unsafe {
        if !IsWindow(Some(target)).as_bool() {
            return false;
        }
        let mut win_pid = 0u32;
        GetWindowThreadProcessId(target, Some(&mut win_pid));
        if win_pid != GetCurrentProcessId() {
            return false;
        }
        let mut buf = [0u16; 64];
        let len = GetClassNameW(target, &mut buf) as usize;
        if String::from_utf16_lossy(&buf[..len]) != app.window_class() {
            return false;
        }
        needs_restore(WindowStyles {
            style: GetWindowLongPtrW(target, GWL_STYLE) as u32,
            ex_style: GetWindowLongPtrW(target, GWL_EXSTYLE) as u32,
        })
    }
}

unsafe extern "system" fn sink_wndproc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    if msg == WM_OFFTAB_HOST {
        // Watching a (possibly wrong) pid can only ever trigger extra uncloaking: safe.
        if wparam.0 != 0 {
            set_host_pid(wparam.0 as u32);
        }
        return LRESULT(SINK_OK);
    }
    if msg == WM_OFFTAB_CLOAK {
        let target = HWND(lparam.0 as *mut c_void);
        let cloak = wparam.0 != 0;
        let Some(app) = sink_app() else {
            return LRESULT(0);
        };
        // Uncloaking is always allowed (it can only make a window visible again). A window
        // the host has not adopted yet may be cloaked only temporarily (see PRE_CLOAKED).
        let mut pre = false;
        if cloak && !is_cloakable(target, app) {
            if !is_own_app_window(target, app) {
                return LRESULT(0);
            }
            pre = true;
        }
        forget_pre_cloaked(target.0 as isize);
        let ok = set_cloak(target, cloak);
        if ok && pre {
            if let Ok(mut g) = PRE_CLOAKED.lock() {
                g.push((target.0 as isize, Instant::now()));
            }
        }
        return if ok { LRESULT(SINK_OK) } else { LRESULT(0) };
    }
    DefWindowProcW(hwnd, msg, wparam, lparam)
}
