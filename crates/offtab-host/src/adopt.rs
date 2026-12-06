use std::ffi::c_void;

use offtab_core::app::AppKind;
use offtab_core::filter;
use offtab_core::layout::Rect;
use offtab_core::model::{Tab, TabState};
use offtab_core::state::{self, Orphan, PersistedState};
use offtab_core::style::{self, WindowStyles};
use windows::Win32::Foundation::HWND;
use windows::Win32::UI::WindowsAndMessaging::{WS_MAXIMIZE, WS_VISIBLE};

use crate::paths;
use crate::restore::taskbar_list;
use crate::win::window::{
    get_rect, get_restore_rect, get_styles, hide_window_async, is_iconic, is_visible, is_window,
    is_zoomed, post_close, raise_and_position, set_ex_style_only, set_foreground, set_rect,
    set_styles, set_styles_and_rect, show_maximize, show_normal, show_restore, show_window,
    window_text,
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
    //    Keep `WS_EX_APPWINDOW` initially so the active Office window owns the taskbar/dock
    //    entry directly under the pinned Word/Excel/PowerPoint icon; `sync_group` hides
    //    inactive tabs from the taskbar so only one button exists per app.
    let current = get_styles(hwnd);
    set_styles_and_rect(
        hwnd,
        style::with_taskbar_entry(style::managed(current), true),
        is_valid_doc_rect(doc_rect).then_some(doc_rect),
    );

    // 4. Ensure this newly adopted window is registered on the taskbar until `sync_group`
    //    assigns the single active taskbar entry for the group.
    if let Some(tb) = taskbar_list() {
        // SAFETY: COM object initialized on this thread.
        let _ = unsafe { tb.AddTab(hwnd) };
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
        let was_maximized = tab.original.style & WS_MAXIMIZE.0 != 0;
        if was_maximized {
            let unmax = WindowStyles {
                style: tab.original.style & !WS_MAXIMIZE.0,
                ex_style: tab.original.ex_style,
            };
            set_styles(hwnd, unmax);
            set_rect(hwnd, tab.original_rect);
            show_maximize(hwnd);
        } else {
            set_styles(hwnd, tab.original);
            set_rect(hwnd, tab.original_rect);
            show_window(hwnd);
        }
        if let Some(tb) = taskbar_list() {
            // SAFETY: COM object initialized on this thread.
            let _ = unsafe { tb.AddTab(hwnd) };
        }
    }

    state.orphans.retain(|o| o.hwnd != tab.hwnd);
    if let Err(e) = state::save(&paths::state_file(), state) {
        eprintln!("không lưu được trạng thái sau khi nhả cửa sổ ({e})");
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
            ex_style: tab.original.ex_style,
        };
        set_styles(hwnd, clean);
        if current.style & WS_VISIBLE.0 != 0 {
            if let Some(tb) = taskbar_list() {
                // SAFETY: COM object initialized on this thread.
                let _ = unsafe { tb.AddTab(hwnd) };
            }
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

/// Toggles whether an adopted Office window represents its app group on Windows Taskbar,
/// Alt+Tab, and third-party docks (e.g. `windock`). Only the active tab is visible on the
/// taskbar so pinned Word/Excel/PowerPoint icons light up natively without duplicate buttons.
pub fn set_taskbar_visible(hwnd: HWND, visible: bool) {
    if !is_window(hwnd) {
        return;
    }
    let current = get_styles(hwnd);
    let desired = style::with_taskbar_entry(current, visible);
    if desired.ex_style != current.ex_style {
        set_ex_style_only(hwnd, desired.ex_style);
    }
    if let Some(tb) = taskbar_list() {
        // SAFETY: COM object initialized on this thread.
        unsafe {
            if visible {
                let _ = tb.AddTab(hwnd);
            } else {
                let _ = tb.DeleteTab(hwnd);
            }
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

/// Asynchronously hides a visible attached Office window (used on minimize/move/resize,
/// not on regular tab switches so Word keeps its GPU surface warm).
#[allow(dead_code)]
pub fn hide_tab(hwnd: HWND) {
    if is_window(hwnd) && is_visible(hwnd) {
        hide_window_async(hwnd);
    }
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
