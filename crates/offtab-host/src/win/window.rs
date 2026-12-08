use offtab_core::layout::Rect;
use offtab_core::style::WindowStyles;
use windows::Win32::Foundation::{HWND, LPARAM, POINT, RECT, WPARAM};
use windows::Win32::System::LibraryLoader::{GetModuleHandleW, GetProcAddress};
use windows::Win32::UI::Input::KeyboardAndMouse::{GetAsyncKeyState, VK_LBUTTON};
use windows::Win32::UI::WindowsAndMessaging::{
    GetAncestor, GetClassNameW, GetCursorPos, GetForegroundWindow, GetGUIThreadInfo, GetWindow,
    GetWindowLongPtrW, GetWindowPlacement, GetWindowRect, GetWindowTextW, GetWindowThreadProcessId,
    IsIconic, IsWindow, IsWindowVisible, IsZoomed, PostMessageW, SetForegroundWindow,
    SetWindowLongPtrW, SetWindowPos, ShowWindow, ShowWindowAsync, GA_ROOTOWNER, GUITHREADINFO,
    GUI_INMOVESIZE, GWL_EXSTYLE, GWL_STYLE, GW_HWNDNEXT, GW_OWNER, HWND_TOP, SC_MINIMIZE,
    SHOW_WINDOW_CMD, SWP_ASYNCWINDOWPOS, SWP_FRAMECHANGED, SWP_HIDEWINDOW, SWP_NOACTIVATE,
    SWP_NOMOVE, SWP_NOSIZE, SWP_NOZORDER, SW_MAXIMIZE, SW_RESTORE, SW_SHOW, SW_SHOWNA,
    SW_SHOWNORMAL, WINDOWPLACEMENT, WM_CLOSE, WM_SYSCOMMAND, WS_EX_TOOLWINDOW, WS_EX_TRANSPARENT,
};

/// The window directly below `hwnd` in the z-order (null at the bottom).
pub fn next_in_zorder(hwnd: HWND) -> HWND {
    // SAFETY: read-only z-order query; an error maps to null.
    unsafe { GetWindow(hwnd, GW_HWNDNEXT) }.unwrap_or_default()
}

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

pub fn window_text(hwnd: HWND) -> String {
    let mut buf = [0u16; 512];
    // SAFETY: buffer is valid for its length; returns chars copied (0 if none).
    let n = unsafe { GetWindowTextW(hwnd, &mut buf) };
    String::from_utf16_lossy(&buf[..n.max(0) as usize])
}

pub fn is_visible(hwnd: HWND) -> bool {
    // SAFETY: read-only visibility query.
    unsafe { IsWindowVisible(hwnd).as_bool() }
}

pub fn is_iconic(hwnd: HWND) -> bool {
    // SAFETY: read-only minimized state query.
    unsafe { IsIconic(hwnd).as_bool() }
}

pub fn is_zoomed(hwnd: HWND) -> bool {
    // SAFETY: read-only maximized state query.
    unsafe { IsZoomed(hwnd).as_bool() }
}

/// True while `hwnd` is in its own modal move / resize loop (the user dragging its title bar
/// or one of its edges), read from the owning thread's GUI state so it works cross-process.
pub fn is_in_move_size(hwnd: HWND) -> bool {
    // SAFETY: read-only thread lookup on a (possibly stale) handle; 0 means no such window.
    let tid = unsafe { GetWindowThreadProcessId(hwnd, None) };
    if tid == 0 {
        return false;
    }
    let mut info = GUITHREADINFO {
        cbSize: std::mem::size_of::<GUITHREADINFO>() as u32,
        ..Default::default()
    };
    // SAFETY: `info` is a valid, correctly sized out-structure for this call.
    if unsafe { GetGUIThreadInfo(tid, &mut info) }.is_err() {
        return false;
    }
    (info.flags.0 & GUI_INMOVESIZE.0) != 0 && info.hwndMoveSize == hwnd
}

/// The visible bounds DWM gives `hwnd` (its window rect minus the invisible resize borders).
/// For a snapped window this is exactly the Snap zone.
pub fn extended_frame_bounds(hwnd: HWND) -> Option<Rect> {
    use windows::Win32::Graphics::Dwm::{DwmGetWindowAttribute, DWMWA_EXTENDED_FRAME_BOUNDS};
    let mut rc = RECT::default();
    // SAFETY: `rc` is a valid out-buffer of exactly the size passed.
    unsafe {
        DwmGetWindowAttribute(
            hwnd,
            DWMWA_EXTENDED_FRAME_BOUNDS,
            &mut rc as *mut RECT as *mut _,
            std::mem::size_of::<RECT>() as u32,
        )
    }
    .ok()?;
    let r = Rect {
        left: rc.left,
        top: rc.top,
        right: rc.right,
        bottom: rc.bottom,
    };
    (r.width() > 0 && r.height() > 0).then_some(r)
}

/// True when Windows Snap arranged `hwnd` into a zone (Win+Arrow, Snap layouts, dragging to a
/// screen edge). `IsWindowArranged` only exists on newer Windows, so it is looked up at run
/// time: linking it directly would stop the host from starting where it is missing.
pub fn is_arranged(hwnd: HWND) -> bool {
    type IsWindowArrangedFn = unsafe extern "system" fn(HWND) -> windows::core::BOOL;
    static FUNC: std::sync::OnceLock<Option<IsWindowArrangedFn>> = std::sync::OnceLock::new();
    let func = FUNC.get_or_init(|| {
        // SAFETY: user32 is always loaded in a GUI process; the export, when present, has
        // exactly the `IsWindowArranged(HWND) -> BOOL` signature.
        unsafe {
            let user32 = GetModuleHandleW(windows::core::w!("user32.dll")).ok()?;
            let p = GetProcAddress(user32, windows::core::s!("IsWindowArranged"))?;
            Some(std::mem::transmute::<
                unsafe extern "system" fn() -> isize,
                IsWindowArrangedFn,
            >(p))
        }
    });
    // SAFETY: read-only query on a (possibly stale) handle.
    func.is_some_and(|f| unsafe { f(hwnd) }.as_bool())
}

/// Current foreground window (may be null).
pub fn foreground() -> HWND {
    // SAFETY: no arguments; returns a possibly-null handle.
    unsafe { GetForegroundWindow() }
}

pub fn is_foreground(hwnd: HWND) -> bool {
    // SAFETY: read-only foreground window query.
    unsafe { GetForegroundWindow() == hwnd }
}

pub fn owner_is_null(hwnd: HWND) -> bool {
    owner_window(hwnd).is_none()
}

pub fn owner_window(hwnd: HWND) -> Option<HWND> {
    // SAFETY: read-only owner query; Err or null handle means no owner window.
    match unsafe { GetWindow(hwnd, GW_OWNER) } {
        Ok(owner) if !owner.0.is_null() => Some(owner),
        _ => None,
    }
}

pub fn root_owner(hwnd: HWND) -> Option<HWND> {
    // SAFETY: read-only ancestor query on a window handle.
    let root = unsafe { GetAncestor(hwnd, GA_ROOTOWNER) };
    if root.0.is_null() || root == hwnd {
        None
    } else {
        Some(root)
    }
}

/// Places `hwnd` immediately behind `after` in Z-order without moving, resizing, or activating.
/// Skips `SetWindowPos` entirely when `hwnd` is already directly behind `after`.
pub fn place_behind(hwnd: HWND, after: HWND) {
    // SAFETY: read-only Z-order neighbor check.
    if unsafe { GetWindow(after, GW_HWNDNEXT) }.ok() == Some(hwnd) {
        return;
    }
    // SAFETY: pure Z-order adjustment on live handles; never changes parent/owner.
    let _ = unsafe {
        SetWindowPos(
            hwnd,
            Some(after),
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        )
    };
}

/// Asynchronous Z-order adjustment for cross-process windows so the host UI thread never stalls.
pub fn place_behind_async(hwnd: HWND, after: HWND) {
    // SAFETY: asynchronous pure Z-order adjustment on live handles; never changes parent/owner.
    let _ = unsafe {
        SetWindowPos(
            hwnd,
            Some(after),
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS,
        )
    };
}

pub fn get_rect(hwnd: HWND) -> Option<Rect> {
    let mut rc = RECT::default();
    // SAFETY: valid out-pointer.
    unsafe { GetWindowRect(hwnd, &mut rc) }.ok()?;
    Some(Rect {
        left: rc.left,
        top: rc.top,
        right: rc.right,
        bottom: rc.bottom,
    })
}

/// Returns the window's normal (restored) rect when minimized or maximized, or its
/// current screen rect otherwise. Avoids recording `-32000,-32000` for minimized windows.
pub fn get_restore_rect(hwnd: HWND) -> Rect {
    if is_iconic(hwnd) || is_zoomed(hwnd) {
        let mut wp = WINDOWPLACEMENT {
            length: std::mem::size_of::<WINDOWPLACEMENT>() as u32,
            ..Default::default()
        };
        // SAFETY: valid WINDOWPLACEMENT out-pointer with `length` initialized.
        if unsafe { GetWindowPlacement(hwnd, &mut wp) }.is_ok() {
            let r = wp.rcNormalPosition;
            return Rect {
                left: r.left,
                top: r.top,
                right: r.right,
                bottom: r.bottom,
            };
        }
    }
    get_rect(hwnd).unwrap_or_default()
}

pub fn show_normal(hwnd: HWND) {
    // SAFETY: standard window state change on a live handle.
    let _ = unsafe { ShowWindow(hwnd, SW_SHOWNORMAL) };
}

pub fn show_restore(hwnd: HWND) {
    // SAFETY: standard window restore on a live handle (unminimizes iconic windows).
    let _ = unsafe { ShowWindow(hwnd, SW_RESTORE) };
}

pub fn show_maximize(hwnd: HWND) {
    // SAFETY: standard window state change on a live handle.
    let _ = unsafe { ShowWindow(hwnd, SW_MAXIMIZE) };
}

pub fn show_minimize(hwnd: HWND) {
    // SAFETY: polite minimize via WM_SYSCOMMAND(SC_MINIMIZE), matching the OS taskbar/dock
    // path (Word 365 ignores direct ShowWindow(SW_MINIMIZE) on caption-stripped OpusApp).
    let _ = unsafe {
        PostMessageW(
            Some(hwnd),
            WM_SYSCOMMAND,
            WPARAM(SC_MINIMIZE as usize),
            LPARAM(0),
        )
    };
}

pub fn show_window(hwnd: HWND) {
    // SAFETY: standard window state change on a live handle.
    let _ = unsafe { ShowWindow(hwnd, SW_SHOW) };
}

/// Reveals a hidden window without stealing activation, delivering `WM_SHOWWINDOW(TRUE, 0)`
/// so Office apps (especially Excel 365's NetUI chrome) always restore/paint their Ribbon
/// and Status Bar cleanly.
pub fn show_window_na(hwnd: HWND) {
    // SAFETY: standard non-activating show on a live handle.
    let _ = unsafe { ShowWindow(hwnd, SW_SHOWNA) };
}

pub fn show_window_async(hwnd: HWND, cmd: SHOW_WINDOW_CMD) {
    // SAFETY: asynchronous show/hide so cross-process calls never stall the host UI thread.
    let _ = unsafe { ShowWindowAsync(hwnd, cmd) };
}

/// Hides `hwnd` synchronously via `SetWindowPos(SWP_HIDEWINDOW)` so Shell/Taskbar/docks
/// immediately evict it (`WS_VISIBLE` -> 0, `EVENT_OBJECT_HIDE`, `HSHELL_WINDOWDESTROYED`)
/// WITHOUT delivering `WM_SHOWWINDOW(FALSE, 0)`, preserving Excel 365's NetUI chrome.
pub fn hide_window_pos(hwnd: HWND) {
    // SAFETY: pure visibility clear on a live handle; never changes parent/owner/activation.
    let _ = unsafe {
        SetWindowPos(
            hwnd,
            None,
            0,
            0,
            0,
            0,
            SWP_HIDEWINDOW | SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE,
        )
    };
}

pub fn hide_window_async(hwnd: HWND) {
    // SAFETY: clears WS_VISIBLE asynchronously via SWP_HIDEWINDOW without sending
    // WM_SHOWWINDOW(FALSE), which would make Excel 365 detach its NetUI Title Bar/Ribbon/Status Bar.
    let _ = unsafe {
        SetWindowPos(
            hwnd,
            None,
            0,
            0,
            0,
            0,
            SWP_HIDEWINDOW
                | SWP_NOMOVE
                | SWP_NOSIZE
                | SWP_NOZORDER
                | SWP_NOACTIVATE
                | SWP_ASYNCWINDOWPOS,
        )
    };
}

/// Raises a live Office document window to the top of Z-order. When it is already visible
/// at `r`, uses asynchronous pure Z-order raise so switching never stalls on Office's UI thread.
/// When transitioning from hidden to visible, positions first and then calls `ShowWindow(SW_SHOWNA)`
/// so Windows delivers `WM_SHOWWINDOW(TRUE, 0)` (which `SWP_SHOWWINDOW` skips).
pub fn raise_and_position(hwnd: HWND, r: Rect, already_visible: bool, already_positioned: bool) {
    if already_visible && already_positioned {
        // SAFETY: async pure Z-order raise on a live handle; 0ms instant switch.
        let _ = unsafe {
            SetWindowPos(
                hwnd,
                Some(HWND_TOP),
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS,
            )
        };
        return;
    }
    let w = r.width().max(1);
    let h = r.height().max(1);
    // SAFETY: positions a live Office window at `r` without changing parent/owner.
    let _ = unsafe { SetWindowPos(hwnd, Some(HWND_TOP), r.left, r.top, w, h, SWP_NOACTIVATE) };
    if !already_visible {
        show_window_na(hwnd);
    }
}

/// Asynchronously shows and places `hwnd` behind `after` at `r` without stealing focus,
/// using `ShowWindowAsync(SW_SHOWNA)` so `WM_SHOWWINDOW(TRUE, 0)` is delivered cleanly.
pub fn show_and_place_behind_async(hwnd: HWND, after: HWND, r: Rect) {
    let w = r.width().max(1);
    let h = r.height().max(1);
    // SAFETY: asynchronous position + Z-order on live handles without SWP_SHOWWINDOW.
    let _ = unsafe {
        SetWindowPos(
            hwnd,
            Some(after),
            r.left,
            r.top,
            w,
            h,
            SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS,
        )
    };
    show_window_async(hwnd, SW_SHOWNA);
    place_behind_async(hwnd, after);
}

/// Asynchronously moves/resizes a cross-process Office window without altering Z-order
/// or stalling the host UI thread.
pub fn set_rect_async(hwnd: HWND, r: Rect) {
    let w = r.width();
    let h = r.height();
    if w <= 0 || h <= 0 {
        return;
    }
    // SAFETY: asynchronous move/resize on a live handle; never changes parent/owner/activation.
    let _ = unsafe {
        SetWindowPos(
            hwnd,
            None,
            r.left,
            r.top,
            w,
            h,
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS,
        )
    };
}

pub fn set_foreground(hwnd: HWND) {
    // SAFETY: standard cross-process foreground switch (never SetFocus / AttachThreadInput).
    let ok = unsafe { SetForegroundWindow(hwnd) }.as_bool();
    crate::trace::log(format_args!("set_foreground {:?} ok={ok}", hwnd.0));
}

pub fn post_close(hwnd: HWND) {
    // SAFETY: asynchronous polite close request so Office can show "Save changes?" if needed.
    let _ = unsafe { PostMessageW(Some(hwnd), WM_CLOSE, WPARAM(0), LPARAM(0)) };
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

/// Updates `GWL_EXSTYLE` (toggling `WS_EX_APPWINDOW` / `WS_EX_TOOLWINDOW`) and notifies
/// DWM/Shell asynchronously via `SWP_FRAMECHANGED | SWP_ASYNCWINDOWPOS` without stalling
/// on Office's UI thread.
pub fn set_ex_style_only(hwnd: HWND, ex_style: u32) {
    // SAFETY: plain extended style write + async frame refresh on a live window handle.
    unsafe {
        SetWindowLongPtrW(hwnd, GWL_EXSTYLE, ex_style as _);
        let _ = SetWindowPos(
            hwnd,
            None,
            0,
            0,
            0,
            0,
            SWP_NOMOVE
                | SWP_NOSIZE
                | SWP_NOZORDER
                | SWP_NOACTIVATE
                | SWP_FRAMECHANGED
                | SWP_ASYNCWINDOWPOS,
        );
    }
}

pub fn set_styles_and_rect(hwnd: HWND, s: WindowStyles, r: Option<Rect>) {
    // SAFETY: plain style-word writes on a window handle; a stale hwnd fails harmlessly.
    unsafe {
        SetWindowLongPtrW(hwnd, GWL_STYLE, s.style as _);
        SetWindowLongPtrW(hwnd, GWL_EXSTYLE, s.ex_style as _);
    }
    let valid_rect = r.filter(|rect| rect.width() > 0 && rect.height() > 0);
    // SAFETY: single SetWindowPos combines SWP_FRAMECHANGED with positioning so adoption
    // incurs one cross-process round-trip instead of two.
    let _ = unsafe {
        match valid_rect {
            Some(rect) => SetWindowPos(
                hwnd,
                None,
                rect.left,
                rect.top,
                rect.width(),
                rect.height(),
                SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
            ),
            None => SetWindowPos(
                hwnd,
                None,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
            ),
        }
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

/// Returns the current cursor position in screen coordinates.
pub fn cursor_pos() -> Option<(i32, i32)> {
    let mut pt = POINT::default();
    // SAFETY: valid out-pointer for read-only cursor query.
    unsafe { GetCursorPos(&mut pt) }.ok()?;
    Some((pt.x, pt.y))
}

/// Returns `true` when the primary mouse button is currently held down.
pub fn is_lbutton_down() -> bool {
    // SAFETY: read-only asynchronous key state query.
    unsafe { GetAsyncKeyState(VK_LBUTTON.0 as i32) < 0 }
}

/// Asynchronously moves a floating detached window to `(left, top)` at the top of Z-order
/// without activating it or changing its size (used during Chrome-style live tear-off drag).
pub fn move_top_async(hwnd: HWND, left: i32, top: i32) {
    // SAFETY: asynchronous move on a live window handle without changing activation.
    let _ = unsafe {
        SetWindowPos(
            hwnd,
            Some(HWND_TOP),
            left,
            top,
            0,
            0,
            SWP_NOSIZE | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS,
        )
    };
}

/// Returns `true` if `target_a` or `target_b` is unobstructed at screen point `(x, y)`
/// beneath `dragged` (no visible, non-toolwindow foreign application sits between
/// `dragged` and the target covering `(x, y)`). Prevents accidentally re-docking a
/// detached Office window into a `Frame` hidden behind another app like Chrome.
pub fn is_drop_target_visible_under(
    dragged: HWND,
    target_a: HWND,
    target_b: Option<HWND>,
    x: i32,
    y: i32,
) -> bool {
    let mut cur = dragged;
    for _ in 0..64 {
        // SAFETY: read-only Z-order traversal.
        let Ok(next) = (unsafe { GetWindow(cur, GW_HWNDNEXT) }) else {
            return false;
        };
        if next.0.is_null() {
            return false;
        }
        cur = next;
        if cur == target_a || Some(cur) == target_b {
            return true;
        }
        if !is_visible(cur) || is_iconic(cur) {
            continue;
        }
        let ex = get_styles(cur).ex_style;
        if ex & (WS_EX_TOOLWINDOW.0 | WS_EX_TRANSPARENT.0) != 0 {
            continue;
        }
        if let Some(r) = get_rect(cur) {
            if x >= r.left && x < r.right && y >= r.top && y < r.bottom {
                return false;
            }
        }
    }
    false
}
