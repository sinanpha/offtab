//! Moving a whole group by its strip: Windows' own move loop, drop slots on other strips,
//! and handing a lone tab's drag to that loop.

use super::*;

pub(super) fn set_drop_slot(hwnd: HWND, inner: &FrameInner, slot: Option<usize>) {
    let changed = {
        let mut v = inner.view.borrow_mut();
        if v.drop_indicator == slot {
            false
        } else {
            v.drop_indicator = slot;
            true
        }
    };
    if changed {
        invalidate_strip(hwnd, inner.hollow_body);
    }
}

/// `other` when it is another strip of the same app as `hwnd`, made on this thread.
pub(super) fn peer_frame<'a>(hwnd: HWND, other: HWND) -> Option<&'a FrameInner> {
    if other == hwnd || other.0.is_null() {
        return None;
    }
    // SAFETY: read-only thread query on a window handle; a dead handle yields 0.
    let thread = unsafe { GetWindowThreadProcessId(other, None) };
    // SAFETY: plain thread id query.
    if thread != unsafe { GetCurrentThreadId() } {
        return None;
    }
    let class = crate::win::window::window_class(other)?;
    if Some(class) != crate::win::window::window_class(hwnd) {
        return None;
    }
    get_inner(other)
}

/// Strip `hwnd` is being moved by its empty area (Windows' move loop), the cursor at
/// `(x, y)`: another strip of the app under the cursor shows where the whole group would
/// land, raised above this group to stay in sight. The host's loop is blocked meanwhile, so
/// the moving strip does this itself.
pub(super) fn group_move_step(hwnd: HWND, inner: &FrameInner, x: i32, y: i32) {
    use crate::win::window::{
        higher_in_zorder, is_drop_target_visible_under, next_in_zorder, place_above, place_behind,
    };
    let (current, own_doc) = {
        let v = inner.view.borrow();
        (v.group_drop, v.active_doc)
    };
    let current = current.filter(|&t| peer_frame(hwnd, t).is_some());
    // The raised strip first, then the others nearest below this one.
    let mut candidates: Vec<HWND> = current.into_iter().collect();
    let mut cur = hwnd;
    for _ in 0..1024 {
        cur = next_in_zorder(cur);
        if cur.0.is_null() {
            break;
        }
        if Some(cur) != current && peer_frame(hwnd, cur).is_some() {
            candidates.push(cur);
        }
    }
    let strips: Vec<(HWND, Rect, usize, i32)> = candidates
        .into_iter()
        .filter_map(|h| {
            let other = peer_frame(hwnd, h)?;
            let v = other.view.borrow();
            // SAFETY: read-only state queries on a live window of this thread.
            let shown = unsafe { IsWindowVisible(h).as_bool() && !IsIconic(h).as_bool() };
            if v.was_minimized || !shown {
                return None;
            }
            Some((h, client_rect_screen(h)?, v.titles.len(), v.scroll_x))
        })
        .collect();
    let target = layout::drop_target(&strips, hwnd, x, y, window_dpi(hwnd)).filter(|&(t, _)| {
        Some(t) == current || {
            let doc = peer_frame(hwnd, t).and_then(|o| o.view.borrow().active_doc);
            is_drop_target_visible_under(hwnd, t, doc, x, y)
        }
    });
    let new = target.map(|(t, _)| t);
    inner.view.borrow_mut().group_drop = new;
    if current != new {
        if let Some(old) = current {
            if let Some(o) = peer_frame(hwnd, old) {
                set_drop_slot(old, o, None);
                let doc = o.view.borrow().active_doc;
                if let Some(doc) = doc {
                    place_behind(old, doc);
                }
            }
        }
    }
    if let Some((t, slot)) = target {
        if let Some(o) = peer_frame(hwnd, t) {
            set_drop_slot(t, o, Some(slot));
        }
        if current != new {
            place_above(t, own_doc.map_or(hwnd, |d| higher_in_zorder(hwnd, d)));
        }
    }
}

/// Like Chrome, the only tab of a strip carries its window as soon as it is dragged past
/// `threshold` either way (`dx`, `dy`: cursor travel since the press). A strip of several tabs
/// instead reorders sideways and tears the tab off when pulled out of the strip.
pub(super) fn lone_tab_carries_window(tab_count: usize, dx: i32, dy: i32, threshold: i32) -> bool {
    tab_count == 1 && (dx.abs() >= threshold || dy.abs() >= threshold)
}

/// Hands a lone tab's drag to Windows' own move loop, as if the strip's empty area had been
/// pressed at client point `(x, y)`: the group moves smoothly, snaps, and can drop on another
/// strip (`WM_MOVING`), exactly like a drag by the empty area.
pub(super) fn hand_to_move_loop(hwnd: HWND, x: i32, y: i32) {
    let (sx, sy) = cursor_screen(hwnd, x, y);
    let point = ((sy as u16 as u32) << 16) | (sx as u16 as u32);
    // SAFETY: releases this window's own capture, then posts a plain caption press to it. The
    // post (not a send) lets this `WM_MOUSEMOVE` return before the modal move loop starts;
    // the loop ends at once if the button is already up.
    unsafe {
        let _ = ReleaseCapture();
        let _ = PostMessageW(
            Some(hwnd),
            WM_NCLBUTTONDOWN,
            WPARAM(HTCAPTION as usize),
            LPARAM(point as i32 as isize),
        );
    }
}

/// Strip `hwnd` starts moving (Windows' move loop): like Chrome, its group comes to the front,
/// strip right above its document. A strip click never activates it (`WS_EX_NOACTIVATE`), so
/// without this a group behind others would be dragged around under them.
pub(super) fn raise_group_for_move(hwnd: HWND, inner: &FrameInner) {
    let doc = inner.view.borrow().active_doc;
    let top = doc.unwrap_or(hwnd);
    // SAFETY: pure z-order change on a live window; no move, resize or activation.
    let _ = unsafe {
        SetWindowPos(
            top,
            Some(HWND_TOP),
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        )
    };
    if top != hwnd {
        crate::win::window::place_above(hwnd, top);
    }
}

/// `WM_NCACTIVATE`'s lParam that makes DefWindowProc change the activation state without
/// repainting the (classic) non-client frame.
pub(super) fn nc_activate_lparam() -> LPARAM {
    LPARAM(-1)
}

/// The empty strip of `hwnd` was pressed: like Chrome, its group comes to the front right
/// away, before (and whether or not) the user moves it.
pub(super) fn caption_pressed(hwnd: HWND, inner: &FrameInner) {
    inner.view.borrow_mut().caption_click_pending = true;
    raise_group_for_move(hwnd, inner);
}

/// The press on the empty strip is over. Without a move (Windows hands the foreground back to
/// the window the user was in), the group's document takes the focus, so the group stays in
/// front instead of the previously focused group's strip being glued back over it.
pub(super) fn caption_released(inner: &FrameInner) {
    let (pending, active) = {
        let mut view = inner.view.borrow_mut();
        (std::mem::take(&mut view.caption_click_pending), view.active)
    };
    if let (true, Some(index)) = (pending, active) {
        inner
            .queue
            .borrow_mut()
            .push_back(FrameMsg::SelectTab(index));
    }
}

/// Strip `hwnd`'s move by its empty area ended (`cancelled`: by Esc, back where it began).
/// Let go on another strip, it asks the host to fold the whole group in there.
pub(super) fn group_move_end(hwnd: HWND, inner: &FrameInner, cancelled: bool) {
    let target = {
        let mut view = inner.view.borrow_mut();
        view.caption_click_pending = false;
        view.group_drop.take()
    };
    let Some(t) = target else {
        // Moved somewhere: like Chrome, the group's document takes the focus.
        let active = inner.view.borrow().active;
        if let (false, Some(index)) = (cancelled, active) {
            inner
                .queue
                .borrow_mut()
                .push_back(FrameMsg::SelectTab(index));
        }
        return;
    };
    let Some(o) = peer_frame(hwnd, t) else {
        return;
    };
    let slot = o.view.borrow().drop_indicator;
    set_drop_slot(t, o, None);
    match slot {
        Some(slot) if !cancelled => {
            inner
                .queue
                .borrow_mut()
                .push_back(FrameMsg::DropGroupOn { target: t, slot });
        }
        _ => {
            let doc = o.view.borrow().active_doc;
            if let Some(doc) = doc {
                crate::win::window::place_behind(t, doc);
            }
        }
    }
}
