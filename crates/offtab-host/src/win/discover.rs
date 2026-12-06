use offtab_core::app::AppKind;
use offtab_core::filter::WindowFacts;
use offtab_core::layout::Rect;
use windows::core::BOOL;
use windows::Win32::Foundation::{HWND, LPARAM, RECT};
use windows::Win32::Graphics::Gdi::{
    EnumDisplayMonitors, GetMonitorInfoW, HDC, HMONITOR, MONITORINFO,
};
use windows::Win32::UI::WindowsAndMessaging::EnumWindows;

use crate::win::process::is_low_integrity;
use crate::win::window::{get_rect, is_visible, owner_is_null, window_class, window_text};

/// Top-level Office document windows (by window class), with their titles.
///
/// Errors if the enumeration itself failed, so "no windows" is never confused with "could not look".
pub fn office_windows() -> windows::core::Result<Vec<(HWND, AppKind, String)>> {
    let mut found: Vec<(HWND, AppKind, String)> = Vec::new();
    // SAFETY: `found` outlives the synchronous EnumWindows call, and the callback is the
    // only user of the pointer passed through LPARAM.
    unsafe { EnumWindows(Some(collect), LPARAM(&mut found as *mut _ as isize)) }?;
    Ok(found)
}

// Must not panic: unwinding out of an `extern "system"` fn aborts the whole process.
// Keep this body to infallible operations (no unwrap/index/arithmetic that can overflow).
unsafe extern "system" fn collect(hwnd: HWND, lparam: LPARAM) -> BOOL {
    // SAFETY: lparam is the `&mut Vec` passed by `office_windows`, alive and unaliased here.
    let found = unsafe { &mut *(lparam.0 as *mut Vec<(HWND, AppKind, String)>) };

    if let Some(class) = window_class(hwnd) {
        if let Some(kind) = AppKind::from_window_class(&class) {
            let title = window_text(hwnd);
            found.push((hwnd, kind, title));
        }
    }
    BOOL(1) // keep enumerating
}

/// Collects the facts needed by `offtab_core::filter::is_document_window`.
pub fn window_facts(hwnd: HWND) -> WindowFacts {
    let rect = get_rect(hwnd).unwrap_or_default();
    WindowFacts {
        visible: is_visible(hwnd),
        width: rect.width(),
        height: rect.height(),
        title: window_text(hwnd),
        owner_is_null: owner_is_null(hwnd),
        low_integrity: is_low_integrity(hwnd),
    }
}

/// Work areas (`rcWork`) of all active display monitors, for `layout::clamp_to_monitors`.
pub fn display_monitors() -> Vec<Rect> {
    let mut monitors: Vec<Rect> = Vec::new();
    // SAFETY: `monitors` outlives the synchronous EnumDisplayMonitors call.
    let _ = unsafe {
        EnumDisplayMonitors(
            None,
            None,
            Some(collect_monitor),
            LPARAM(&mut monitors as *mut _ as isize),
        )
    };
    monitors
}

// Must not panic: unwinding out of an `extern "system"` fn aborts the whole process.
unsafe extern "system" fn collect_monitor(
    hmon: HMONITOR,
    _hdc: HDC,
    _lprect: *mut RECT,
    lparam: LPARAM,
) -> BOOL {
    // SAFETY: lparam is the `&mut Vec<Rect>` passed by `display_monitors`, alive and unaliased.
    let monitors = unsafe { &mut *(lparam.0 as *mut Vec<Rect>) };
    let mut mi = MONITORINFO {
        cbSize: std::mem::size_of::<MONITORINFO>() as u32,
        ..Default::default()
    };
    if unsafe { GetMonitorInfoW(hmon, &mut mi).as_bool() } {
        let r = mi.rcWork;
        monitors.push(Rect {
            left: r.left,
            top: r.top,
            right: r.right,
            bottom: r.bottom,
        });
    }
    BOOL(1)
}
