//! The longer message handlers of the strip window: mouse, wheel, timers, size and display
//! changes. `wndproc` dispatches to them.

use super::*;

pub(super) unsafe fn on_size(hwnd: HWND, _msg: u32, wparam: WPARAM, _lparam: LPARAM) -> LRESULT {
    let kind = wparam.0 as u32;
    if let Some(inner) = get_inner(hwnd) {
        cancel_tooltip(hwnd, inner);
        if kind == SIZE_MINIMIZED {
            let docs: Vec<HWND> = {
                let mut v = inner.view.borrow_mut();
                v.was_minimized = true;
                let mut list = v.attached_docs.clone();
                if let Some(active) = v.active_doc {
                    if !list.contains(&active) {
                        list.push(active);
                    }
                }
                list
            };
            for doc in docs {
                unsafe {
                    if IsWindow(Some(doc)).as_bool()
                        && IsWindowVisible(doc).as_bool()
                        && !crate::cloak::is_cloaked(doc)
                    {
                        crate::win::window::hide_window_async(doc);
                    }
                }
            }
        } else if kind == SIZE_RESTORED || kind == SIZE_MAXIMIZED {
            update_window_region(hwnd, inner);
            let (w, _) = client_size(hwnd);
            let dpi = window_dpi(hwnd);
            if w > 0 {
                let mut v = inner.view.borrow_mut();
                let sl = layout::strip_layout(w, v.titles.len(), dpi, v.scroll_x);
                v.scroll_x = sl.scroll_x;
                if let Some(active_idx) = v.active {
                    v.scroll_x =
                        layout::ensure_tab_visible(w, v.titles.len(), dpi, v.scroll_x, active_idx);
                }
            }
            let suppressed = inner.view.borrow().suppress_doc_sync;
            if !suppressed {
                let doc_to_restore = {
                    let mut v = inner.view.borrow_mut();
                    if v.was_minimized {
                        v.was_minimized = false;
                        v.last_doc_rect = None;
                        v.active_doc
                    } else {
                        None
                    }
                };
                if let Some(doc) = doc_to_restore {
                    if unsafe { IsWindow(Some(doc)).as_bool() } {
                        if unsafe { IsIconic(doc).as_bool() } {
                            let _ = unsafe { ShowWindow(doc, SW_RESTORE) };
                        }
                        if let Some(frame_rect) =
                            client_rect_screen(hwnd).filter(|&r| is_valid_frame_rect(r))
                        {
                            let dpi = window_dpi(hwnd);
                            let border = frame_border_px(hwnd, inner.hollow_body, dpi);
                            let dr = layout::document_rect_with_border(frame_rect, dpi, border);
                            let vis = unsafe { IsWindowVisible(doc).as_bool() };
                            let wr = crate::win::window::doc_window_rect(doc, dr);
                            crate::win::window::raise_and_position(doc, wr, vis, false);
                            let _ = unsafe { SetForegroundWindow(doc) };
                            crate::win::window::place_behind(hwnd, doc);
                        }
                    }
                } else {
                    sync_active_doc_for(hwnd, inner, None, false);
                }
            }
            invalidate_frame(hwnd, inner.hollow_body);
        }
    }
    LRESULT(0)
}

pub(super) unsafe fn on_displaychange(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    if !unsafe { IsIconic(hwnd).as_bool() } {
        if unsafe { IsZoomed(hwnd).as_bool() } {
            let _ = unsafe {
                SetWindowPos(
                    hwnd,
                    None,
                    0,
                    0,
                    0,
                    0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
                )
            };
            if let Some(inner) = get_inner(hwnd) {
                update_window_region(hwnd, inner);
                sync_active_doc_for(hwnd, inner, None, true);
                invalidate_frame(hwnd, inner.hollow_body);
            }
        } else {
            let monitors = crate::win::discover::display_monitors();
            if !monitors.is_empty() {
                if let Some(cur) = client_rect_screen(hwnd) {
                    // Same rule as a dropped group: it may hang past a screen edge,
                    // and only comes back when its strip would be out of reach (a
                    // monitor went away, the resolution shrank).
                    let clamped = layout::keep_strip_reachable(cur, &monitors, window_dpi(hwnd));
                    if clamped != cur {
                        let _ = unsafe {
                            SetWindowPos(
                                hwnd,
                                None,
                                clamped.left,
                                clamped.top,
                                clamped.width().max(1),
                                clamped.height().max(1),
                                SWP_NOZORDER | SWP_NOACTIVATE,
                            )
                        };
                        if let Some(inner) = get_inner(hwnd) {
                            update_window_region(hwnd, inner);
                            sync_active_doc_for(hwnd, inner, None, true);
                            invalidate_frame(hwnd, inner.hollow_body);
                        }
                    }
                }
            }
        }
    }
    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

pub(super) unsafe fn on_mousemove(
    hwnd: HWND,
    _msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    // A capture is only ever taken on a button-down (tab press / drag). If it is still
    // held while no button is down, its button-up was lost; drop it now so the next
    // click over another frame (all frames share this thread) is not routed here.
    const MK_ANY_BUTTON: usize = 0x0001 | 0x0002 | 0x0010; // MK_LBUTTON | MK_RBUTTON | MK_MBUTTON
    if wparam.0 & MK_ANY_BUTTON == 0 && unsafe { GetCapture() } == hwnd {
        crate::trace::log(format_args!("stale capture released on {:?}", hwnd.0));
        // SAFETY: releases a capture this thread holds; WM_CAPTURECHANGED resets state.
        let _ = unsafe { ReleaseCapture() };
    }
    let mut should_redraw = false;
    let mut need_track = false;
    let mut hollow_body = false;
    let mut arm_tooltip = false;
    let mut hide_tooltip = false;
    let mut swap_tooltip = false;
    let mut start_slide = false;
    if let Some(inner) = get_inner(hwnd) {
        hollow_body = inner.hollow_body;
        let (x, y) = lparam_xy(lparam);
        let (w, _) = client_size(hwnd);
        let dpi = window_dpi(hwnd);

        // Chrome-style tab drag: horizontal reorder inside the strip corridor,
        // vertical tear-off detach when pulled outside, and live window movement +
        // re-dock drop indicator while holding the mouse button.
        // Moving a window this thread owns (a lone tab drags its own frame) is
        // synchronous and re-enters this procedure: move only once `view` is released.
        let mut tear_off_move: Option<(HWND, i32, i32)> = None;
        // Client point the press on a lone tab began at, once it is dragged away.
        let mut move_loop_from: Option<(i32, i32)> = None;
        let drag_handled = {
            let mut view = inner.view.borrow_mut();
            if let Some(mut drag) = view.drag_tab {
                if drag.tear_off.is_none()
                    && !drag.tear_off_requested
                    && lone_tab_carries_window(
                        view.titles.len(),
                        x - drag.start_x,
                        y - drag.start_y,
                        layout::scale(6, dpi),
                    )
                {
                    move_loop_from = Some((drag.start_x, drag.start_y));
                } else if let Some(to) = drag.tear_off {
                    let (sx, sy) = cursor_screen(hwnd, x, y);
                    if to.last == Some((sx, sy)) {
                        // Moving the window under a still cursor sends another
                        // `WM_MOUSEMOVE` at the same point: nothing to do.
                        return LRESULT(0);
                    }
                    // `drag` is written back to `view.drag_tab` below.
                    drag.tear_off = Some(TearOffDrag {
                        last: Some((sx, sy)),
                        ..to
                    });
                    tear_off_move = Some((to.hwnd, sx - to.grab_x, sy - to.grab_y));
                    // One pending notification is enough: App reads the latest point.
                    let mut queue = inner.queue.borrow_mut();
                    if matches!(queue.back(), Some(FrameMsg::TearOffMoved { .. })) {
                        queue.pop_back();
                    }
                    queue.push_back(FrameMsg::TearOffMoved {
                        screen_x: sx,
                        screen_y: sy,
                    });
                } else if !drag.tear_off_requested {
                    if layout::is_tear_off_y(y, dpi) {
                        drag.tear_off_requested = true;
                        drag.active = true;
                        hide_tooltip = true;
                        view.slide.set(drag.index, 0.0);
                        view.raised = None;
                        should_redraw = true;
                        let screen = cursor_screen(hwnd, x, y);
                        inner.queue.borrow_mut().push_back(FrameMsg::BeginTearOff {
                            index: drag.index,
                            screen_x: screen.0,
                            screen_y: screen.1,
                        });
                    } else {
                        let threshold = layout::scale(6, dpi);
                        if !drag.active && (x - drag.start_x).abs() >= threshold {
                            drag.active = true;
                            hide_tooltip = true;
                            // Like Chrome: no hover highlight while a tab is dragged
                            // (it would stay on a slot other tabs slide through).
                            view.hover = Hit::Nothing;
                            should_redraw = true;
                        }
                        if drag.active && w > 0 {
                            let sl = layout::strip_layout(w, view.titles.len(), dpi, view.scroll_x);
                            let attached_count = view.titles.len();
                            if attached_count >= 2 {
                                // Like Chrome: the tab follows the cursor and swaps
                                // with a neighbour once its centre crosses into it.
                                let tw = sl.tab_w.max(1);
                                let last = attached_count.min(view.titles.len()).max(1) - 1;
                                let slot_x0 = |i: usize| sl.tabs_left + i as i32 * tw - sl.scroll_x;
                                let tab_x0 = (x - drag.grab_dx).clamp(slot_x0(0), slot_x0(last));
                                let centre = tab_x0 + tw / 2 - sl.tabs_left + sl.scroll_x;
                                let target = (centre.max(0) / tw).clamp(0, last as i32) as usize;
                                if target != drag.index {
                                    inner.queue.borrow_mut().push_back(FrameMsg::ReorderTab {
                                        from: drag.index,
                                        to: target,
                                    });
                                    // Show the new order now; App confirms it shortly.
                                    reorder_view(&mut view, drag.index, target);
                                    view.slide.on_reorder(drag.index, target, tw);
                                    drag.index = target;
                                }
                                view.slide
                                    .set(drag.index, (tab_x0 - slot_x0(drag.index)) as f32);
                                view.raised = Some(drag.index);
                                start_slide = true;
                                should_redraw = true;
                            }
                        }
                    }
                }
                view.drag_tab = move_loop_from.is_none().then_some(drag);
                true
            } else {
                false
            }
        };
        if let Some((cx, cy)) = move_loop_from {
            hand_to_move_loop(hwnd, cx, cy);
            return LRESULT(0);
        }
        if let Some((to, left, top)) = tear_off_move {
            crate::win::window::move_async(to, left, top);
        }
        if drag_handled {
            if hide_tooltip {
                cancel_tooltip(hwnd, inner);
            }
            if start_slide {
                start_slide_timer(hwnd, inner);
            }
            if should_redraw {
                invalidate_strip(hwnd, hollow_body);
            }
            return LRESULT(0);
        }

        let mut view = inner.view.borrow_mut();
        let hit = layout::hit_test_scrolled(w, view.titles.len(), dpi, view.scroll_x, x, y);
        if view.hover != hit {
            view.hover = hit;
            should_redraw = true;
        }
        match hit {
            Hit::Tab(i) | Hit::TabClose(i) => {
                if view.tooltip_tab != Some(i) {
                    view.tooltip_tab = Some(i);
                    // Like Chrome: once a card is up, moving to the next tab swaps
                    // it at once instead of hiding and waiting again.
                    if inner.tooltip.borrow().is_visible() {
                        swap_tooltip = true;
                    } else {
                        hide_tooltip = true;
                        arm_tooltip = true;
                    }
                }
            }
            _ => {
                if view.tooltip_tab.is_some() {
                    view.tooltip_tab = None;
                    hide_tooltip = true;
                }
            }
        }
        if !view.tracking_leave {
            view.tracking_leave = true;
            need_track = true;
        }
    }
    if hide_tooltip {
        if let Some(inner) = get_inner(hwnd) {
            let _ = unsafe { KillTimer(Some(hwnd), TIMER_TOOLTIP) };
            inner.tooltip.borrow_mut().hide();
        }
    }
    if arm_tooltip || swap_tooltip {
        let delay = if swap_tooltip {
            TOOLTIP_SWAP_DELAY_MS
        } else {
            TOOLTIP_DELAY_MS
        };
        // SAFETY: one-shot hover card delay on this live frame handle.
        let _ = unsafe { SetTimer(Some(hwnd), TIMER_TOOLTIP, delay, None) };
    }
    if need_track {
        let mut tme = TRACKMOUSEEVENT {
            cbSize: std::mem::size_of::<TRACKMOUSEEVENT>() as u32,
            dwFlags: TME_LEAVE,
            hwndTrack: hwnd,
            dwHoverTime: 0,
        };
        // SAFETY: valid TRACKMOUSEEVENT struct for this live hwnd.
        let _ = unsafe { TrackMouseEvent(&mut tme) };
    }
    if should_redraw {
        invalidate_strip(hwnd, hollow_body);
    }
    LRESULT(0)
}

pub(super) unsafe fn on_timer(hwnd: HWND, msg: u32, wparam: WPARAM, lparam: LPARAM) -> LRESULT {
    if wparam.0 == TIMER_SLIDE {
        if let Some(inner) = get_inner(hwnd) {
            let moving = {
                let mut v = inner.view.borrow_mut();
                let now = Instant::now();
                let dt = v.slide_tick.map_or(SLIDE_FRAME_MS as f32, |t| {
                    now.duration_since(t).as_secs_f32() * 1000.0
                });
                v.slide_tick = Some(now);
                let pinned = v
                    .drag_tab
                    .filter(|d| d.active && d.tear_off.is_none() && !d.tear_off_requested)
                    .map(|d| d.index);
                let moving = v.slide.step(dt, pinned);
                if !moving {
                    v.slide_tick = None;
                    if pinned.is_none() {
                        v.raised = None;
                    }
                }
                moving
            };
            if !moving {
                // SAFETY: stops this frame's own animation timer.
                let _ = unsafe { KillTimer(Some(hwnd), TIMER_SLIDE) };
            }
            invalidate_strip(hwnd, inner.hollow_body);
        }
        return LRESULT(0);
    }
    if wparam.0 == TIMER_TOOLTIP {
        let _ = unsafe { KillTimer(Some(hwnd), TIMER_TOOLTIP) };
        if let Some(inner) = get_inner(hwnd) {
            let payload = {
                let v = inner.view.borrow();
                if v.drag_tab.is_some() {
                    None
                } else {
                    v.tooltip_tab.and_then(|idx| {
                        let preview = v.previews.get(idx)?.clone();
                        if preview.title.trim().is_empty() {
                            return None;
                        }
                        Some((idx, preview, v.titles.len(), v.scroll_x))
                    })
                }
            };
            if let Some((idx, preview, tab_count, scroll_x)) = payload {
                if let Some(frame_rect) = client_rect_screen(hwnd) {
                    let dpi = window_dpi(hwnd);
                    let sl = layout::strip_layout(frame_rect.width(), tab_count, dpi, scroll_x);
                    let tab_x0 = sl.tabs_left + (idx as i32).saturating_mul(sl.tab_w) - sl.scroll_x;
                    // Card's left edge lines up with the tab, as in Chrome.
                    let anchor_x = frame_rect.left + tab_x0.max(sl.tabs_left);
                    let anchor_y = frame_rect.top
                        + layout::scale(layout::STRIP_HEIGHT_DIP, dpi)
                        + layout::scale(4, dpi);
                    let theme = inner
                        .renderer
                        .borrow()
                        .as_ref()
                        .map(TabStripRenderer::theme)
                        .unwrap_or(ThemeMode::DarkGray);
                    inner
                        .tooltip
                        .borrow_mut()
                        .show(&preview, anchor_x, anchor_y, dpi, theme);
                }
            }
        }
        return LRESULT(0);
    }
    unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
}

pub(super) unsafe fn on_mousewheel(
    hwnd: HWND,
    _msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    let mut should_redraw = false;
    let mut hollow_body = false;
    if let Some(inner) = get_inner(hwnd) {
        cancel_tooltip(hwnd, inner);
        hollow_body = inner.hollow_body;
        let (sx, sy) = lparam_xy(lparam);
        let mut pt = POINT { x: sx, y: sy };
        if unsafe { ScreenToClient(hwnd, &mut pt).as_bool() } {
            let (w, _) = client_size(hwnd);
            let dpi = window_dpi(hwnd);
            let strip_h = layout::scale(layout::STRIP_HEIGHT_DIP, dpi);
            if pt.y >= 0 && pt.y < strip_h && w > 0 {
                let delta = ((wparam.0 >> 16) as i16) as i32;
                let mut view = inner.view.borrow_mut();
                let sl = layout::strip_layout(w, view.titles.len(), dpi, view.scroll_x);
                if sl.overflowing && delta != 0 {
                    let notches = (delta.abs() / 120).max(1);
                    let step = sl.tab_w.saturating_mul(notches);
                    let next = if delta > 0 {
                        sl.scroll_x.saturating_sub(step)
                    } else {
                        sl.scroll_x.saturating_add(step)
                    }
                    .clamp(0, sl.max_scroll);
                    if next != view.scroll_x {
                        view.scroll_x = next;
                        view.hover = layout::hit_test_scrolled(
                            w,
                            view.titles.len(),
                            dpi,
                            view.scroll_x,
                            pt.x,
                            pt.y,
                        );
                        should_redraw = true;
                    }
                }
            }
        }
    }
    if should_redraw {
        invalidate_strip(hwnd, hollow_body);
    }
    LRESULT(0)
}

pub(super) unsafe fn on_lbuttondown(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    if reroute_stray_click(hwnd, msg, wparam) {
        return LRESULT(0);
    }
    let mut should_redraw = false;
    let mut hollow_body = false;
    if let Some(inner) = get_inner(hwnd) {
        cancel_tooltip(hwnd, inner);
        hollow_body = inner.hollow_body;
        let (x, y) = lparam_xy(lparam);
        let (w, _) = client_size(hwnd);
        let dpi = window_dpi(hwnd);
        let (tab_count, scroll_x) = {
            let v = inner.view.borrow();
            (v.titles.len(), v.scroll_x)
        };
        let hit = layout::hit_test_scrolled(w, tab_count, dpi, scroll_x, x, y);
        {
            // Strip buttons ("+", "×", scroll arrows) must not leave the keyboard on the
            // strip: on button-up, hand the foreground to the Office window of this
            // group the user was in (its dialog or document), or to the active document
            // when the click came from another app.
            let mut v = inner.view.borrow_mut();
            let fg = click_foreground();
            v.refocus_on_up = if needs_refocus_after_click(hit) {
                match v.active_doc {
                    Some(doc) if same_process(fg, doc) => Some(fg),
                    other => other,
                }
            } else {
                None
            };
        }
        match hit {
            Hit::Tab(i) => {
                inner.queue.borrow_mut().push_back(FrameMsg::SelectTab(i));
                let can_drag = {
                    let mut v = inner.view.borrow_mut();
                    // Even a lone tab drags: pulled off the strip, it moves its window.
                    if tab_count >= 1 {
                        let sl = layout::strip_layout(w, tab_count, dpi, scroll_x);
                        let tab_x0 =
                            sl.tabs_left + i as i32 * sl.tab_w - sl.scroll_x + v.slide.offset_px(i);
                        v.drag_tab = Some(TabDrag {
                            index: i,
                            start_x: x,
                            start_y: y,
                            grab_dx: x - tab_x0,
                            active: false,
                            tear_off: None,
                            tear_off_requested: false,
                        });
                        true
                    } else {
                        false
                    }
                };
                if can_drag {
                    // SAFETY: captures mouse until WM_LBUTTONUP / WM_CAPTURECHANGED.
                    unsafe {
                        SetCapture(hwnd);
                    }
                }
            }
            Hit::ScrollLeft | Hit::ScrollRight => {
                let mut view = inner.view.borrow_mut();
                let sl = layout::strip_layout(w, view.titles.len(), dpi, view.scroll_x);
                let step = sl.tab_w.max(1);
                let next = if hit == Hit::ScrollLeft {
                    sl.scroll_x.saturating_sub(step)
                } else {
                    sl.scroll_x.saturating_add(step)
                }
                .clamp(0, sl.max_scroll);
                if next != view.scroll_x {
                    view.scroll_x = next;
                    view.hover =
                        layout::hit_test_scrolled(w, view.titles.len(), dpi, view.scroll_x, x, y);
                    should_redraw = true;
                }
            }
            Hit::TabClose(_) | Hit::NewTab => {
                // Fire CloseTab / NewTab on mouse-up so releasing the mouse button
                // cannot steal focus from Word's "Save your changes?" modal dialog.
                inner.view.borrow_mut().pressed_hit = Some(hit);
                // SAFETY: capturing mouse on this live window until WM_LBUTTONUP.
                unsafe {
                    SetCapture(hwnd);
                }
            }
            _ => {
                if let Some(fmsg) = hit_to_msg(hit, false) {
                    inner.queue.borrow_mut().push_back(fmsg);
                }
            }
        }
    }
    if should_redraw {
        invalidate_strip(hwnd, hollow_body);
    }
    LRESULT(0)
}

pub(super) unsafe fn on_lbuttonup(
    hwnd: HWND,
    _msg: u32,
    _wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    if let Some(inner) = get_inner(hwnd) {
        let refocus = inner.view.borrow_mut().refocus_on_up.take();
        if let Some(doc) = refocus {
            // SAFETY: read-only queries, then a foreground switch this thread is
            // entitled to (it received the click). Skipped when this Office app already
            // owns the foreground (its own dialog or new document wins).
            unsafe {
                let fg = GetForegroundWindow();
                if IsWindow(Some(doc)).as_bool() && !same_process(fg, doc) {
                    let ok = SetForegroundWindow(doc).as_bool();
                    crate::trace::log(format_args!(
                        "refocus after strip click {:?} ok={ok}",
                        doc.0
                    ));
                }
            }
        }
        let (pressed, drag, had_drop_ind) = {
            let mut v = inner.view.borrow_mut();
            (
                v.pressed_hit.take(),
                v.drag_tab.take(),
                v.drop_indicator.take().is_some(),
            )
        };
        if drag.is_some() || pressed.is_some() {
            // SAFETY: balanced ReleaseCapture after SetCapture in WM_LBUTTONDOWN.
            let _ = unsafe { ReleaseCapture() };
        }
        if let Some(drag) = drag {
            if drag.tear_off.is_some() {
                let (x, y) = lparam_xy(lparam);
                let (sx, sy) = cursor_screen(hwnd, x, y);
                inner.queue.borrow_mut().push_back(FrameMsg::EndTearOff {
                    screen_x: sx,
                    screen_y: sy,
                    drop: true,
                });
            } else if !drag.tear_off_requested {
                inner.queue.borrow_mut().push_back(FrameMsg::FinishTabDrag);
                if drag.active {
                    start_slide_timer(hwnd, inner);
                }
            }
            if had_drop_ind {
                invalidate_strip(hwnd, inner.hollow_body);
            }
        }
        if let Some(pressed_hit) = pressed {
            let (x, y) = lparam_xy(lparam);
            let (w, _) = client_size(hwnd);
            let dpi = window_dpi(hwnd);
            let (tab_count, scroll_x) = {
                let v = inner.view.borrow();
                (v.titles.len(), v.scroll_x)
            };
            let hit = layout::hit_test_scrolled(w, tab_count, dpi, scroll_x, x, y);
            if hit == pressed_hit {
                if let Some(fmsg) = hit_to_msg(hit, false) {
                    inner.queue.borrow_mut().push_back(fmsg);
                }
                inner.view.borrow_mut().hover = Hit::Nothing;
                invalidate_strip(hwnd, inner.hollow_body);
            }
        }
    }
    LRESULT(0)
}
