use offtab_core::app::AppKind;
use windows::core::BOOL;
use windows::Win32::Foundation::{HWND, LPARAM};
use windows::Win32::UI::WindowsAndMessaging::{EnumWindows, GetClassNameW, GetWindowTextW};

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

    let mut class = [0u16; 256];
    // SAFETY: buffer is valid for its length; returns chars copied (0 on failure).
    let n = unsafe { GetClassNameW(hwnd, &mut class) };
    if n > 0 {
        let class = String::from_utf16_lossy(&class[..n as usize]);
        if let Some(kind) = AppKind::from_window_class(&class) {
            let mut text = [0u16; 512];
            // SAFETY: buffer is valid for its length; returns chars copied (0 if none).
            let t = unsafe { GetWindowTextW(hwnd, &mut text) };
            let title = String::from_utf16_lossy(&text[..t.max(0) as usize]);
            found.push((hwnd, kind, title));
        }
    }
    BOOL(1) // keep enumerating
}
