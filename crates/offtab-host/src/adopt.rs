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
    is_zoomed, post_close, raise_and_position, set_foreground, set_rect, set_styles, show_maximize,
    show_normal, show_restore, show_window, window_text,
};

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
    //    styles so we never re-inject WS_MAXIMIZE into the restored window.
    let current = get_styles(hwnd);
    set_styles(hwnd, style::managed(current));

    // 4. Position snugly inside the frame's cutout below the tab strip.
    set_rect(hwnd, doc_rect);

    // 5. Remove the Office window's own taskbar button (the frame owns the taskbar entry).
    if let Some(tb) = taskbar_list() {
        // SAFETY: COM object initialized on this thread.
        let _ = unsafe { tb.DeleteTab(hwnd) };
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

/// Shows, positions, and brings an adopted tab's Office window to the foreground.
/// Unminimizes iconic windows (`SW_RESTORE`) and skips move/resize when already visible at
/// `doc_rect` for instant 0ms tab switching. Never calls `SetFocus` / `AttachThreadInput`.
pub fn activate_tab(hwnd: HWND, doc_rect: Rect) {
    if !is_window(hwnd) {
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
