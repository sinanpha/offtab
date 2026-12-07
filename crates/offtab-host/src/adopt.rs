use std::ffi::c_void;

use offtab_core::app::AppKind;
use offtab_core::filter;
use offtab_core::layout::Rect;
use offtab_core::model::{Tab, TabState};
use offtab_core::state::{self, Orphan, PersistedState};
use offtab_core::style::{self, WindowStyles};
use windows::Win32::Foundation::HWND;
use windows::Win32::UI::WindowsAndMessaging::{
    SetWindowLongPtrW, SetWindowPos, ShowWindow, GWL_EXSTYLE, HWND_TOP, SWP_FRAMECHANGED,
    SWP_NOACTIVATE, SWP_SHOWWINDOW, SW_HIDE, WS_MAXIMIZE, WS_VISIBLE,
};

use crate::paths;
use crate::restore::taskbar_set_tab;
use crate::win::window::{
    get_rect, get_restore_rect, get_styles, is_iconic, is_visible, is_window, is_zoomed,
    post_close, raise_and_position, set_ex_style_only, set_foreground, set_rect, set_styles,
    set_styles_and_rect, show_and_place_behind_async, show_maximize, show_normal, show_restore,
    show_window, window_text,
};

/// Rejects Windows' minimized `(-32000, -32000)` sentinel and degenerate tiny rects while
/// accepting negative coordinates on left/top secondary monitors.
pub(crate) fn is_valid_doc_rect(r: Rect) -> bool {
    r.left > -20_000 && r.top > -20_000 && r.width() >= 100 && r.height() >= 60
}

/// Adopts a top-level Office document window under the tab strip.
///
/// Order is a safety invariant (Review Focus #2): original styles and rect are persisted
/// as an `Orphan` in `state.json` **before** any style or geometry change is applied, so a
/// crash at any point still leaves a recoverable record. Never calls `SetParent`, never
/// changes owner, and never calls `AttachThreadInput`.
pub fn adopt(
    hwnd: HWND,
    app: AppKind,
    doc_rect: Rect,
    register_taskbar: bool,
    state: &mut PersistedState,
) -> std::io::Result<Tab> {
    let raw_hwnd = hwnd.0 as isize;
    let original = get_styles(hwnd);
    let original_rect = get_restore_rect(hwnd);
    let raw_title = window_text(hwnd);
    let title = filter::extract_document_name(&raw_title, app)
        .filter(|s| !s.is_empty())
        .map(str::to_string)
        .unwrap_or(raw_title);

    // 1. Persist orphan record FIRST, before touching the window.
    state.orphans.retain(|o| o.hwnd != raw_hwnd);
    state.orphans.push(Orphan {
        hwnd: raw_hwnd,
        original,
        original_rect,
    });
    state::save(&paths::state_file(), state)?;

    // 2. If maximized or minimized, restore to normal state first so Windows releases
    //    maximized bounds before we strip frame bits and position into `doc_rect`.
    if is_zoomed(hwnd) || is_iconic(hwnd) {
        show_normal(hwnd);
    }

    // 3. Re-read current styles (without WS_MAXIMIZE/WS_MINIMIZE) before applying managed
    //    styles and positioning into `doc_rect` in a single SWP_FRAMECHANGED call.
    //    Only register on the taskbar immediately when `register_taskbar` is true (first tab
    //    of the group); otherwise `sync_group_inner` hides the old tab FIRST before promoting
    //    this tab so docks never flash 2 previews simultaneously.
    let current = get_styles(hwnd);
    let managed = if register_taskbar {
        style::with_taskbar_entry(style::managed(current), true)
    } else {
        style::managed(current)
    };
    set_styles_and_rect(
        hwnd,
        managed,
        is_valid_doc_rect(doc_rect).then_some(doc_rect),
    );

    if register_taskbar {
        taskbar_set_tab(hwnd, true);
    }

    Ok(Tab {
        hwnd: raw_hwnd,
        title,
        path: None,
        original,
        original_rect,
        state: TabState::Attached,
    })
}

/// Releases a previously adopted Office document window back to a normal top-level window
/// and removes its orphan record from `state.json` after restoration.
pub fn release(tab: &Tab, state: &mut PersistedState) {
    let hwnd = HWND(tab.hwnd as *mut c_void);
    if is_window(hwnd) {
        if is_iconic(hwnd) {
            show_restore(hwnd);
        }
        let clean_ex = tab.original.ex_style & !style::WS_EX_TOOLWINDOW;
        let was_maximized = tab.original.style & WS_MAXIMIZE.0 != 0;
        if was_maximized {
            let unmax = WindowStyles {
                style: tab.original.style & !WS_MAXIMIZE.0,
                ex_style: clean_ex,
            };
            set_styles(hwnd, unmax);
            set_rect(hwnd, tab.original_rect);
            show_maximize(hwnd);
        } else {
            set_styles(
                hwnd,
                WindowStyles {
                    style: tab.original.style,
                    ex_style: clean_ex,
                },
            );
            set_rect(hwnd, tab.original_rect);
            show_window(hwnd);
        }
        taskbar_set_tab(hwnd, true);
    }

    state.orphans.retain(|o| o.hwnd != tab.hwnd);
    if let Err(e) = state::save(&paths::state_file(), state) {
        eprintln!("không lưu được trạng thái sau khi nhả cửa sổ ({e})");
    }
}

/// Releases an adopted Office document window into a standalone floating window at `rect`
/// (Chrome-style tear-off detach). Strips `WS_MAXIMIZE` and `WS_EX_TOOLWINDOW` and registers
/// it on the taskbar so it immediately gets its own dock/taskbar/Alt+Tab preview.
/// When `activate` is `false`, uses `SWP_NOACTIVATE` so `Frame` keeps `SetCapture` unbroken
/// while dragging the detached window live under the cursor.
pub fn release_at(tab: &Tab, rect: Rect, activate: bool, state: &mut PersistedState) {
    let hwnd = HWND(tab.hwnd as *mut c_void);
    if is_window(hwnd) {
        if is_iconic(hwnd) {
            show_restore(hwnd);
        }
        let floating = WindowStyles {
            style: tab.original.style & !WS_MAXIMIZE.0,
            ex_style: tab.original.ex_style & !style::WS_EX_TOOLWINDOW,
        };
        set_styles(hwnd, floating);
        let w = rect.width().max(200);
        let h = rect.height().max(150);
        // SAFETY: positions and shows a live standalone Office window at `HWND_TOP`.
        let _ = unsafe {
            SetWindowPos(
                hwnd,
                Some(HWND_TOP),
                rect.left,
                rect.top,
                w,
                h,
                SWP_FRAMECHANGED | SWP_SHOWWINDOW | SWP_NOACTIVATE,
            )
        };
        taskbar_set_tab(hwnd, true);
        if activate {
            set_foreground(hwnd);
        }
    }

    state.orphans.retain(|o| o.hwnd != tab.hwnd);
    if let Err(e) = state::save(&paths::state_file(), state) {
        eprintln!("không lưu được trạng thái sau khi tách cửa sổ ({e})");
    }
}

/// Restores original frame styles on a hidden/recycled Office window WITHOUT showing it
/// (`ShowWindow(SW_SHOW)` is intentionally omitted because Office closed the document and
/// returned the `OpusApp` window to its internal hidden pool).
pub fn release_recycled(tab: &Tab, state: &mut PersistedState) {
    let hwnd = HWND(tab.hwnd as *mut c_void);
    if is_window(hwnd) {
        // Preserve the window's live WS_VISIBLE bit so we NEVER resurrect Word's hidden
        // recycled pool window into a visible zombie window that blocks process exit.
        let current = get_styles(hwnd);
        let clean = WindowStyles {
            style: (tab.original.style & !(WS_MAXIMIZE.0 | WS_VISIBLE.0))
                | (current.style & WS_VISIBLE.0),
            ex_style: tab.original.ex_style & !style::WS_EX_TOOLWINDOW,
        };
        set_styles(hwnd, clean);
        if current.style & WS_VISIBLE.0 != 0 {
            taskbar_set_tab(hwnd, true);
        }
    }

    let before = state.orphans.len();
    state.orphans.retain(|o| o.hwnd != tab.hwnd);
    if state.orphans.len() != before {
        if let Err(e) = state::save(&paths::state_file(), state) {
            eprintln!("không lưu được trạng thái sau khi dọn cửa sổ tái sử dụng ({e})");
        }
    }
}

/// Ensures an adopted Office window's taskbar/dock visibility matches `visible`.
/// Chrome-style single-preview mode: only the active attached tab is visible (`WS_EX_APPWINDOW`,
/// no `WS_EX_TOOLWINDOW`, `AddTab`), while inactive attached tabs set `WS_EX_TOOLWINDOW` and
/// `DeleteTab`. Detached windows are released with normal styles so each gets its own preview.
/// When `known_matches` is `true`, skips both `SetWindowLongPtrW` and the `ITaskbarList` COM RPC
/// if `GWL_EXSTYLE` still matches.
pub fn sync_taskbar_visible(hwnd: HWND, visible: bool, known_matches: bool) {
    if !is_window(hwnd) {
        return;
    }
    let current = get_styles(hwnd);
    let desired = style::with_taskbar_entry(current, visible);
    let style_changed = desired.ex_style != current.ex_style;
    if style_changed {
        set_ex_style_only(hwnd, desired.ex_style);
    }
    if !known_matches || style_changed {
        taskbar_set_tab(hwnd, visible);
    }
}

/// Applies `WS_EX_TOOLWINDOW` (and clears `WS_EX_APPWINDOW`) to an inactive attached tab
/// using the MSDN-compliant `SW_HIDE -> SetWindowLongPtrW -> DeleteTab -> re-show behind Frame`
/// sequence:
/// 1. `SW_HIDE` fires `EVENT_OBJECT_HIDE` / `HSHELL_WINDOWDESTROYED` so both `explorer.exe`
///    and third-party docks (MyDockFinder/WinDock) immediately evict `hwnd` from their preview
///    cache (eliminating the 2-preview flash on hover).
/// 2. Re-showing `hwnd` directly behind `frame_hwnd` at `doc_rect` happens AFTER
///    `WS_EX_TOOLWINDOW` is already set, so Shell/docks ignore the re-show while `hwnd` stays
///    warm (`WS_VISIBLE == true`) for 0ms tab switches and Excel never treats `WM_CLOSE` on
///    1 workbook as quitting the entire application.
pub fn hide_from_taskbar_keep_warm(
    hwnd: HWND,
    frame_hwnd: HWND,
    doc_rect: Rect,
    known_hidden: bool,
) {
    if !is_window(hwnd) {
        return;
    }
    let current = get_styles(hwnd);
    let desired = style::with_taskbar_entry(current, false);
    let style_changed = desired.ex_style != current.ex_style;
    if style_changed {
        if is_visible(hwnd) {
            // SAFETY: active_doc already covers `doc_rect` opaquely; synchronous SW_HIDE notifies
            // Shell/docks before applying WS_EX_TOOLWINDOW.
            let _ = unsafe { ShowWindow(hwnd, SW_HIDE) };
        }
        // SAFETY: apply WS_EX_TOOLWINDOW while hidden per MSDN taskbar guidance.
        unsafe {
            SetWindowLongPtrW(hwnd, GWL_EXSTYLE, desired.ex_style as _);
        }
        taskbar_set_tab(hwnd, false);
        if !is_iconic(hwnd) && is_valid_doc_rect(doc_rect) {
            let w = doc_rect.width().max(1);
            let h = doc_rect.height().max(1);
            // SAFETY: re-show behind `frame_hwnd` AFTER WS_EX_TOOLWINDOW is set (no focus steal).
            let _ = unsafe {
                SetWindowPos(
                    hwnd,
                    Some(frame_hwnd),
                    doc_rect.left,
                    doc_rect.top,
                    w,
                    h,
                    SWP_SHOWWINDOW | SWP_NOACTIVATE | SWP_FRAMECHANGED,
                )
            };
        }
        return;
    }

    if !known_hidden {
        taskbar_set_tab(hwnd, false);
    }
    if !is_iconic(hwnd) && is_valid_doc_rect(doc_rect) {
        let pos_ok = is_visible(hwnd)
            && get_rect(hwnd).is_some_and(|r| {
                (r.left - doc_rect.left).abs() <= 2
                    && (r.top - doc_rect.top).abs() <= 2
                    && (r.right - doc_rect.right).abs() <= 2
                    && (r.bottom - doc_rect.bottom).abs() <= 2
            });
        if !pos_ok {
            show_and_place_behind_async(hwnd, frame_hwnd, doc_rect);
        }
    }
}

/// Shows, positions, and brings an adopted tab's Office window to the foreground.
/// Unminimizes iconic windows (`SW_RESTORE`) and skips move/resize when already visible at
/// `doc_rect` for instant 0ms tab switching. Never calls `SetFocus` / `AttachThreadInput`.
pub fn activate_tab(hwnd: HWND, doc_rect: Rect) {
    if !is_window(hwnd) || !is_valid_doc_rect(doc_rect) {
        return;
    }
    if is_iconic(hwnd) {
        show_restore(hwnd);
    }
    let vis = is_visible(hwnd);
    let pos_ok = get_rect(hwnd).is_some_and(|r| {
        (r.left - doc_rect.left).abs() <= 1
            && (r.top - doc_rect.top).abs() <= 1
            && (r.right - doc_rect.right).abs() <= 1
            && (r.bottom - doc_rect.bottom).abs() <= 1
    });
    raise_and_position(hwnd, doc_rect, vis, pos_ok);
    set_foreground(hwnd);
}

/// Displays `hwnd` directly behind `frame_hwnd` at `doc_rect` WITHOUT calling
/// `SetForegroundWindow`, so `Frame` keeps `SetCapture` alive during tab drag / tear-off
/// and newly detached windows stay visually in front.
pub fn show_tab_behind_frame(hwnd: HWND, frame_hwnd: HWND, doc_rect: Rect) {
    if !is_window(hwnd) || !is_valid_doc_rect(doc_rect) {
        return;
    }
    if is_iconic(hwnd) {
        show_restore(hwnd);
    }
    let w = doc_rect.width().max(1);
    let h = doc_rect.height().max(1);
    // SAFETY: places live Office window immediately behind `frame_hwnd` without stealing focus.
    let _ = unsafe {
        SetWindowPos(
            hwnd,
            Some(frame_hwnd),
            doc_rect.left,
            doc_rect.top,
            w,
            h,
            SWP_SHOWWINDOW | SWP_NOACTIVATE,
        )
    };
}

/// Politely asks an Office document window to close via `WM_CLOSE`.
/// Never removes the tab immediately: Office may prompt "Save changes?" and the user may Cancel.
pub fn request_close(hwnd: HWND) {
    if is_window(hwnd) {
        post_close(hwnd);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn valid_doc_rect_rejects_minimized_and_tiny_rects_and_accepts_negative_monitor() {
        assert!(!is_valid_doc_rect(Rect {
            left: -32_000,
            top: -32_000,
            right: -32_000,
            bottom: -32_000,
        }));
        assert!(!is_valid_doc_rect(Rect {
            left: -32_000,
            top: -31_932,
            right: -31_999,
            bottom: -31_931,
        }));
        assert!(!is_valid_doc_rect(Rect {
            left: 0,
            top: 68,
            right: 50,
            bottom: 100,
        }));
        assert!(is_valid_doc_rect(Rect {
            left: 0,
            top: 68,
            right: 1920,
            bottom: 1040,
        }));
        assert!(is_valid_doc_rect(Rect {
            left: -1680,
            top: 68,
            right: 0,
            bottom: 1050,
        }));
    }
}
