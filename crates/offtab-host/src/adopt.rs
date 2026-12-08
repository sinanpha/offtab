use std::ffi::c_void;

use offtab_core::app::AppKind;
use offtab_core::filter;
use offtab_core::layout::Rect;
use offtab_core::model::{Tab, TabState};
use offtab_core::state::{self, Orphan, PersistedState};
use offtab_core::style::{self, WindowStyles};
use windows::Win32::Foundation::HWND;
use windows::Win32::UI::WindowsAndMessaging::{
    SetWindowPos, HWND_TOP, SWP_FRAMECHANGED, SWP_NOACTIVATE, WS_MAXIMIZE, WS_VISIBLE,
};

use crate::cloak;
use crate::paths;
use crate::restore::taskbar_set_tab;
use crate::win::window::{
    get_rect, get_restore_rect, get_styles, hide_window_pos, is_iconic, is_visible, is_window,
    is_zoomed, place_behind, post_close, raise_and_position, set_ex_style_only, set_foreground,
    set_rect, set_styles, set_styles_and_rect, show_maximize, show_normal, show_restore,
    show_window, show_window_na, window_text,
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
    //    Always keep `WS_EX_APPWINDOW` (and NEVER set `WS_EX_TOOLWINDOW` on Office windows,
    //    because Excel's NetUI chrome collapses its Title Bar & Ribbon on tool windows!).
    let current = get_styles(hwnd);
    set_styles_and_rect(
        hwnd,
        style::with_taskbar_entry(style::managed(current), true),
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
        cloak::uncloak_if_cloaked(hwnd);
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
        cloak::uncloak_if_cloaked(hwnd);
        if is_iconic(hwnd) {
            show_restore(hwnd);
        }
        let was_visible = is_visible(hwnd);
        let floating = WindowStyles {
            style: tab.original.style & !WS_MAXIMIZE.0,
            ex_style: tab.original.ex_style & !style::WS_EX_TOOLWINDOW,
        };
        set_styles(hwnd, floating);
        let w = rect.width().max(200);
        let h = rect.height().max(150);
        // SAFETY: positions a live standalone Office window at `HWND_TOP`; if hidden,
        // `show_window_na` below reveals it with `WM_SHOWWINDOW(TRUE, 0)`.
        let _ = unsafe {
            SetWindowPos(
                hwnd,
                Some(HWND_TOP),
                rect.left,
                rect.top,
                w,
                h,
                SWP_FRAMECHANGED | SWP_NOACTIVATE,
            )
        };
        if !was_visible {
            show_window_na(hwnd);
        }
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
        // Office may reuse this pooled window for the next document: it must not stay cloaked.
        cloak::uncloak_if_cloaked(hwnd);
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

/// Hides an inactive attached Office tab cleanly via `SetWindowPos(SWP_HIDEWINDOW)` +
/// `ITaskbarList::DeleteTab` WITHOUT calling `ShowWindow(SW_HIDE)` or setting `WS_EX_TOOLWINDOW`:
/// - `SWP_HIDEWINDOW` clears `WS_VISIBLE` and fires `EVENT_OBJECT_HIDE` + `HSHELL_WINDOWDESTROYED`,
///   so Windows Taskbar, Alt+Tab, and third-party docks (MyDockFinder/WinDock) see ONLY the 1 active
///   tab with zero 2-preview flash.
/// - Skipping `ShowWindow(SW_HIDE)` avoids sending `WM_SHOWWINDOW(FALSE, 0)`, which causes Excel 365's
///   NetUI chrome (`MsoDockTop` / `MsoDockBottom`) to detach its Title Bar, Ribbon, and Status Bar.
pub fn hide_inactive_tab(hwnd: HWND, known_hidden: bool) {
    if !is_window(hwnd) {
        return;
    }
    let was_visible = is_visible(hwnd);
    if was_visible {
        // active_doc already covers `doc_rect` opaquely (0px wallpaper flash);
        // synchronous SWP_HIDEWINDOW evicts `hwnd` from Shell/docks without WM_SHOWWINDOW(FALSE).
        hide_window_pos(hwnd);
    }
    if was_visible || !known_hidden {
        taskbar_set_tab(hwnd, false);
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
    // A cloaked tab is already rendered at `doc_rect`: uncloaking shows it instantly.
    cloak::uncloak_if_cloaked(hwnd);
    set_foreground(hwnd);
}

/// Conceals an inactive attached tab by DWM-cloaking it through the add-in sink instead of
/// hiding it. The window stays `WS_VISIBLE`, positioned under `active` at `doc_rect`, and keeps
/// its rendered surface, so switching back is an instant uncloak with no repaint (Excel 365
/// rebuilds its NetUI Ribbon after every re-show, flashing a see-through Ribbon for
/// 100–450ms). Cloaked windows are skipped by the taskbar and Alt+Tab, preserving the single
/// preview. Returns `false` (caller falls back to `hide_inactive_tab`) when no sink answers.
pub fn cloak_inactive_tab(hwnd: HWND, active: HWND, doc_rect: Rect) -> bool {
    if !is_window(hwnd) || !is_valid_doc_rect(doc_rect) {
        return false;
    }
    let was_cloaked = cloak::is_cloaked(hwnd);
    if !was_cloaked && !cloak::request(hwnd, true) {
        return false;
    }
    if is_iconic(hwnd) {
        show_restore(hwnd);
    }
    let pos_ok = get_rect(hwnd).is_some_and(|r| {
        (r.left - doc_rect.left).abs() <= 1
            && (r.top - doc_rect.top).abs() <= 1
            && (r.right - doc_rect.right).abs() <= 1
            && (r.bottom - doc_rect.bottom).abs() <= 1
    });
    let visible = is_visible(hwnd);
    if !visible || !pos_ok {
        // SAFETY: moves a live (now cloaked, so invisible) Office window under `active`.
        let _ = unsafe {
            SetWindowPos(
                hwnd,
                Some(active),
                doc_rect.left,
                doc_rect.top,
                doc_rect.width().max(1),
                doc_rect.height().max(1),
                SWP_NOACTIVATE,
            )
        };
    }
    if !visible {
        // Shown while cloaked: Office renders it off-screen-equivalent, ready for the next switch.
        show_window_na(hwnd);
        place_behind(hwnd, active);
    }
    if !was_cloaked {
        taskbar_set_tab(hwnd, false);
    }
    true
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
    let was_visible = is_visible(hwnd);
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
            SWP_NOACTIVATE,
        )
    };
    if !was_visible {
        show_window_na(hwnd);
        place_behind(hwnd, frame_hwnd);
    }
    cloak::uncloak_if_cloaked(hwnd);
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
