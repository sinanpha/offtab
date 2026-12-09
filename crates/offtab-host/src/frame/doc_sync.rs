//! Keeping the active document snug below the strip: the window region, and moving the
//! document (and the cloaked inactive tabs) when the frame moves or resizes.

use super::*;

/// Carves a hollow cutout below the tab strip via `SetWindowRgn` so `Frame` can NEVER
/// cover the Office document window underneath — even when `Frame` is foreground or maximized.
pub(super) fn update_window_region(hwnd: HWND, inner: &FrameInner) {
    if !inner.hollow_body {
        return;
    }
    if unsafe { IsIconic(hwnd).as_bool() } {
        return;
    }
    let mut win_rc = RECT::default();
    if unsafe { GetWindowRect(hwnd, &mut win_rc) }.is_err() {
        return;
    }
    let Some(client) = client_rect_screen(hwnd) else {
        return;
    };
    let w = client.width();
    let h = client.height();
    if w <= 0 || h <= 0 {
        return;
    }
    let dx = client.left - win_rc.left;
    let dy = client.top - win_rc.top;
    let dpi = window_dpi(hwnd);
    let strip_h = layout::scale(layout::STRIP_HEIGHT_DIP, dpi).min(h);
    let border_px = frame_border_px(hwnd, true, dpi);
    let key = (dx, dy, w, h, strip_h, border_px);

    {
        let mut view = inner.view.borrow_mut();
        if view.last_rgn_key == Some(key) {
            return;
        }
        view.last_rgn_key = Some(key);
    }

    // SAFETY: creating GDI regions for this live frame; Windows takes ownership on SetWindowRgn != 0.
    unsafe {
        let rgn = if border_px == 0 || h <= strip_h + border_px {
            CreateRectRgn(dx, dy, dx + w, dy + strip_h)
        } else {
            let outer = CreateRectRgn(dx, dy, dx + w, dy + h);
            let hole_left = dx + border_px;
            let hole_top = dy + strip_h;
            let hole_right = (dx + w - border_px).max(hole_left);
            let hole_bottom = (dy + h - border_px).max(hole_top);
            let hole = CreateRectRgn(hole_left, hole_top, hole_right, hole_bottom);
            let _ = CombineRgn(Some(outer), Some(outer), Some(hole), RGN_DIFF);
            let _ = DeleteObject(hole.into());
            outer
        };
        if SetWindowRgn(hwnd, Some(rgn), true) == 0 {
            let _ = DeleteObject(rgn.into());
        }
    }
}

pub(super) fn hide_inactive_docs(view: &ViewState) {
    for &h in &view.attached_docs {
        if Some(h) == view.active_doc {
            continue;
        }
        // SAFETY: temporarily hide non-iconic inactive tabs ONLY during an active
        // interactive drag/resize (`WM_ENTERSIZEMOVE` -> `WM_EXITSIZEMOVE`) so they
        // never peek out or lag; `WM_EXITSIZEMOVE` immediately re-shows them behind
        // `Frame` at the new `doc_rect` (they already carry `WS_EX_TOOLWINDOW`).
        unsafe {
            if IsWindow(Some(h)).as_bool()
                && IsWindowVisible(h).as_bool()
                && !IsIconic(h).as_bool()
                && !crate::cloak::is_cloaked(h)
            {
                crate::win::window::hide_window_async(h);
            }
        }
    }
}

pub(super) fn sync_active_doc_for(
    frame_hwnd: HWND,
    inner: &FrameInner,
    dpi_override: Option<u32>,
    force: bool,
) {
    // SAFETY: skip positioning when the frame is minimized (rect is off-screen).
    if unsafe { IsIconic(frame_hwnd).as_bool() } {
        return;
    }
    let doc = {
        let v = inner.view.borrow();
        if v.suppress_doc_sync {
            return;
        }
        v.active_doc
    };
    let Some(doc) = doc else {
        return;
    };
    // SAFETY: skip if the Office window has already closed.
    if !unsafe { IsWindow(Some(doc)).as_bool() } {
        return;
    }
    let Some(frame_rect) = client_rect_screen(frame_hwnd) else {
        return;
    };
    if !is_valid_frame_rect(frame_rect) {
        return;
    }
    let dpi = dpi_override.unwrap_or_else(|| window_dpi(frame_hwnd));
    let border_px = frame_border_px(frame_hwnd, inner.hollow_body, dpi);
    let doc_rect = layout::document_rect_with_border(frame_rect, dpi, border_px);
    let doc_raw = doc.0 as isize;
    {
        let mut view = inner.view.borrow_mut();
        if !force && view.last_doc_rect == Some((doc_raw, doc_rect)) {
            return;
        }
        view.last_doc_rect = Some((doc_raw, doc_rect));
    }
    // `doc_rect` is what the user should see; the window itself also spans Office's
    // invisible resize borders around it.
    let win_rect = crate::win::window::doc_window_rect(doc, doc_rect);
    // Asynchronous cross-process move/resize (SWP_ASYNCWINDOWPOS | SWP_NOZORDER) keeps
    // the tab strip silky smooth during drag/resize without stalling on Office's UI thread.
    // SAFETY: live Office window handle; no SetParent/owner/AttachThreadInput.
    let _ = unsafe {
        SetWindowPos(
            doc,
            None,
            win_rect.left,
            win_rect.top,
            win_rect.width().max(1),
            win_rect.height().max(1),
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS,
        )
    };
    // Keep cloaked inactive tabs sized to the new document rect (once the drag ends), so
    // uncloaking them later shows an already re-laid-out window instead of a resize repaint.
    let cloaked_docs: Vec<HWND> = {
        let v = inner.view.borrow();
        if v.in_size_move {
            Vec::new()
        } else {
            v.attached_docs
                .iter()
                .copied()
                .filter(|&h| h != doc && crate::cloak::is_cloaked(h))
                .collect()
        }
    };
    for h in cloaked_docs {
        crate::win::window::set_rect_async(h, crate::win::window::doc_window_rect(h, doc_rect));
    }
}
