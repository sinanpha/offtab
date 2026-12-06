use offtab_core::app::AppKind;
use windows::Win32::Foundation::{HWND, LPARAM};
use windows::Win32::UI::WindowsAndMessaging::{EnumWindows, GetClassNameW, GetWindowTextW};
use windows_core::BOOL;

/// Top-level Office document windows (by window class), with their titles.
pub fn office_windows() -> Vec<(HWND, AppKind, String)> {
    let mut found: Vec<(HWND, AppKind, String)> = Vec::new();
    // SAFETY: `found` outlives the synchronous EnumWindows call, and the callback is the
    // only user of the pointer passed through LPARAM.
    let _ = unsafe { EnumWindows(Some(collect), LPARAM(&mut found as *mut _ as isize)) };
    found
}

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
