use offtab_core::layout::Rect;
use offtab_core::style::WindowStyles;
use windows::Win32::Foundation::HWND;
use windows::Win32::UI::WindowsAndMessaging::{
    GetClassNameW, GetWindowLongPtrW, IsWindow, SetWindowLongPtrW, SetWindowPos, GWL_EXSTYLE,
    GWL_STYLE, SWP_FRAMECHANGED, SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE, SWP_NOZORDER,
};

pub fn is_window(hwnd: HWND) -> bool {
    // SAFETY: read-only handle validity check; safe for any handle value including null/stale.
    unsafe { IsWindow(Some(hwnd)).as_bool() }
}

pub fn window_class(hwnd: HWND) -> Option<String> {
    let mut buf = [0u16; 256];
    // SAFETY: buffer is valid for its length; returns chars copied (0 on failure).
    let n = unsafe { GetClassNameW(hwnd, &mut buf) };
    if n <= 0 {
        return None;
    }
    Some(String::from_utf16_lossy(&buf[..n as usize]))
}

pub fn get_styles(hwnd: HWND) -> WindowStyles {
    // SAFETY: read-only query; an invalid hwnd just yields 0.
    let (style, ex_style) = unsafe {
        (
            GetWindowLongPtrW(hwnd, GWL_STYLE),
            GetWindowLongPtrW(hwnd, GWL_EXSTYLE),
        )
    };
    // Style words are 32 bits wide; truncating the pointer-sized value is intended.
    WindowStyles {
        style: style as u32,
        ex_style: ex_style as u32,
    }
}

pub fn set_styles(hwnd: HWND, s: WindowStyles) {
    // SAFETY: plain style-word writes on a window handle; a stale hwnd makes the call fail harmlessly.
    unsafe {
        SetWindowLongPtrW(hwnd, GWL_STYLE, s.style as _);
        SetWindowLongPtrW(hwnd, GWL_EXSTYLE, s.ex_style as _);
    }
    // SAFETY: no pointers; flags only make the non-client area recompute, no move/resize/reorder.
    // Failure (window gone) is not actionable here.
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
}

pub fn set_rect(hwnd: HWND, r: Rect) {
    let w = r.width();
    let h = r.height();
    if w <= 0 || h <= 0 {
        return;
    }
    // SAFETY: plain window positioning on a live handle; SWP_NOZORDER | SWP_NOACTIVATE
    // avoids stealing focus during startup cleanup.
    let _ = unsafe {
        SetWindowPos(
            hwnd,
            None,
            r.left,
            r.top,
            w,
            h,
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
        )
    };
}
