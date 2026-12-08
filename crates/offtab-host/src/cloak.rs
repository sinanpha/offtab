//! Host side of the in-process cloak sink (see `offtab_core::sink`).
//!
//! DWM refuses `DWMWA_CLOAK` from another process (`E_ACCESSDENIED`), so the host asks the
//! add-in's message-only sink window inside the Office process to do it. Reading the cloaked
//! state (`DWMWA_CLOAKED`) works cross-process, so the host never keeps its own bookkeeping
//! of which window is cloaked: DWM is the single source of truth.

use std::cell::RefCell;
use std::collections::HashMap;
use std::ffi::c_void;

use offtab_core::sink::{sink_window_title, SINK_CLASS, SINK_OK, WM_OFFTAB_CLOAK, WM_OFFTAB_HOST};
use windows::core::PCWSTR;
use windows::Win32::Foundation::{HWND, LPARAM, WPARAM};
use windows::Win32::Graphics::Dwm::{DwmGetWindowAttribute, DWMWA_CLOAKED};
use windows::Win32::System::Threading::GetCurrentProcessId;
use windows::Win32::UI::WindowsAndMessaging::{
    FindWindowExW, GetWindowThreadProcessId, IsWindow, SendMessageTimeoutW, HWND_MESSAGE,
    SMTO_ABORTIFHUNG,
};

/// The sink runs on its own thread inside Office, so it answers even while Office's UI
/// thread is busy; this timeout only guards against a hung or dying process.
const SINK_TIMEOUT_MS: u32 = 300;
/// `DWMWA_CLOAKED` bit for "cloaked by the owning app" (never the Shell's virtual-desktop bit).
const DWM_CLOAKED_APP: u32 = 0x1;

thread_local! {
    static SINKS: RefCell<HashMap<u32, isize>> = RefCell::new(HashMap::new());
}

fn wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

fn window_pid(hwnd: HWND) -> u32 {
    let mut pid = 0u32;
    // SAFETY: read-only query; an invalid hwnd leaves pid at 0.
    unsafe { GetWindowThreadProcessId(hwnd, Some(&mut pid)) };
    pid
}

/// Finds (and caches) the sink window of the Office process `pid`.
fn sink_for_pid(pid: u32) -> Option<HWND> {
    if pid == 0 {
        return None;
    }
    let cached = SINKS.with(|s| s.borrow().get(&pid).copied());
    if let Some(raw) = cached {
        let h = HWND(raw as *mut c_void);
        // SAFETY: read-only validity check; also guards against a recycled handle value.
        if unsafe { IsWindow(Some(h)).as_bool() } && window_pid(h) == pid {
            return Some(h);
        }
        SINKS.with(|s| s.borrow_mut().remove(&pid));
    }
    let class = wide(SINK_CLASS);
    let title = wide(&sink_window_title(pid));
    // SAFETY: strings outlive the call; searches only message-only windows.
    let found = unsafe {
        FindWindowExW(
            Some(HWND_MESSAGE),
            None,
            PCWSTR(class.as_ptr()),
            PCWSTR(title.as_ptr()),
        )
    }
    .ok()
    .filter(|h| !h.0.is_null() && window_pid(*h) == pid)?;
    // Register this host with the sink so it uncloaks everything if this process dies, even
    // when this host was started after the add-in's own pipe session ended.
    let mut ignored = 0usize;
    // SAFETY: plain integer message to the add-in's own window class; bounded by a timeout.
    let _ = unsafe {
        SendMessageTimeoutW(
            found,
            WM_OFFTAB_HOST,
            WPARAM(GetCurrentProcessId() as usize),
            LPARAM(0),
            SMTO_ABORTIFHUNG,
            SINK_TIMEOUT_MS,
            Some(&mut ignored),
        )
    };
    SINKS.with(|s| s.borrow_mut().insert(pid, found.0 as isize));
    Some(found)
}

/// `true` when `hwnd` is currently cloaked by its own (Office) process.
pub fn is_cloaked(hwnd: HWND) -> bool {
    let mut cloaked = 0u32;
    // SAFETY: `cloaked` is a valid 4-byte out buffer for the duration of the call.
    let ok = unsafe {
        DwmGetWindowAttribute(
            hwnd,
            DWMWA_CLOAKED,
            &mut cloaked as *mut u32 as *mut c_void,
            std::mem::size_of::<u32>() as u32,
        )
        .is_ok()
    };
    ok && cloaked & DWM_CLOAKED_APP != 0
}

/// Asks the add-in in `hwnd`'s process to cloak/uncloak it. Returns `false` when no sink is
/// running there (add-in not loaded, older add-in) or DWM refused, so callers fall back.
pub fn request(hwnd: HWND, cloak: bool) -> bool {
    let Some(sink) = sink_for_pid(window_pid(hwnd)) else {
        return false;
    };
    let mut result = 0usize;
    // SAFETY: plain integer message to the add-in's own window class; bounded by a timeout.
    let sent = unsafe {
        SendMessageTimeoutW(
            sink,
            WM_OFFTAB_CLOAK,
            WPARAM(usize::from(cloak)),
            LPARAM(hwnd.0 as isize),
            SMTO_ABORTIFHUNG,
            SINK_TIMEOUT_MS,
            Some(&mut result),
        )
    };
    sent.0 != 0 && result as isize == SINK_OK
}

/// Makes `hwnd` visible again if (and only if) it is cloaked. Cheap no-op otherwise.
pub fn uncloak_if_cloaked(hwnd: HWND) {
    if is_cloaked(hwnd) {
        let _ = request(hwnd, false);
    }
}
