//! The strip window's message dispatch.

use super::*;

pub(super) unsafe extern "system" fn wndproc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            // SAFETY: lparam points to CREATESTRUCTW during WM_NCCREATE.
            let cs = unsafe { &*(lparam.0 as *const CREATESTRUCTW) };
            // SAFETY: store raw Rc pointer into GWLP_USERDATA (`as usize as _` works on x64 and i686).
            unsafe { SetWindowLongPtrW(hwnd, GWLP_USERDATA, cs.lpCreateParams as usize as _) };
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_NCCALCSIZE => {
            if wparam.0 != 0 {
                // SAFETY: lparam points to NCCALCSIZE_PARAMS when wparam is TRUE.
                let params = unsafe { &mut *(lparam.0 as *mut NCCALCSIZE_PARAMS) };
                // When maximized, Windows inflates the frame past monitor edges by the hidden
                // resize border; clamp rgrc[0] to the monitor's work area so the strip isn't clipped.
                if unsafe { IsZoomed(hwnd).as_bool() } {
                    let monitor = unsafe { MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST) };
                    let mut mi = MONITORINFO {
                        cbSize: std::mem::size_of::<MONITORINFO>() as u32,
                        ..Default::default()
                    };
                    if unsafe { GetMonitorInfoW(monitor, &mut mi).as_bool() } {
                        params.rgrc[0] = mi.rcWork;
                    }
                }
            }
            LRESULT(0)
        }

        WM_NCHITTEST => {
            let (tab_count, scroll_x) = get_inner(hwnd)
                .map(|inner| {
                    let v = inner.view.borrow();
                    (v.titles.len(), v.scroll_x)
                })
                .unwrap_or((0, 0));
            let (sx, sy) = lparam_xy(lparam);
            let dpi = window_dpi(hwnd);
            crate::nonclient::hit_test_nc(hwnd, POINT { x: sx, y: sy }, dpi, tab_count, scroll_x)
        }

        WM_NCLBUTTONDBLCLK => {
            if wparam.0 as u32 == HTCAPTION {
                if let Some(inner) = get_inner(hwnd) {
                    inner.queue.borrow_mut().push_back(FrameMsg::ToggleMaximize);
                }
                return LRESULT(0);
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_NCLBUTTONDOWN => {
            let ht = wparam.0 as u32;
            let fmsg = match ht {
                HTMINBUTTON => Some(FrameMsg::Minimize),
                HTMAXBUTTON => Some(FrameMsg::ToggleMaximize),
                HTCLOSE => Some(FrameMsg::CloseGroup),
                _ => None,
            };
            if let Some(fmsg) = fmsg {
                if let Some(inner) = get_inner(hwnd) {
                    inner.queue.borrow_mut().push_back(fmsg);
                }
                // Do not forward HT*BUTTON clicks to DefWindowProcW, which would paint classic
                // Win95/Aero ghost buttons over the Direct2D strip.
                return LRESULT(0);
            }
            let caption = ht == HTCAPTION;
            if caption {
                if let Some(inner) = get_inner(hwnd) {
                    caption_pressed(hwnd, inner);
                }
            }
            // On HTCAPTION this runs Windows' move loop and returns once the button is up.
            let result = unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) };
            if caption {
                if let Some(inner) = get_inner(hwnd) {
                    caption_released(inner);
                }
            }
            result
        }

        WM_NCMOUSEMOVE => {
            let mut should_redraw = false;
            let mut need_track = false;
            let mut hollow_body = false;
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                hollow_body = inner.hollow_body;
                let (sx, sy) = lparam_xy(lparam);
                let mut pt = POINT { x: sx, y: sy };
                let _ = unsafe { ScreenToClient(hwnd, &mut pt) };
                let (w, _) = client_size(hwnd);
                let dpi = window_dpi(hwnd);
                let mut view = inner.view.borrow_mut();
                let hit =
                    layout::hit_test_scrolled(w, view.titles.len(), dpi, view.scroll_x, pt.x, pt.y);
                if view.hover != hit {
                    view.hover = hit;
                    should_redraw = true;
                }
                if !view.tracking_nc_leave {
                    view.tracking_nc_leave = true;
                    need_track = true;
                }
            }
            if need_track {
                let mut tme = TRACKMOUSEEVENT {
                    cbSize: std::mem::size_of::<TRACKMOUSEEVENT>() as u32,
                    dwFlags: TME_LEAVE | TME_NONCLIENT,
                    hwndTrack: hwnd,
                    dwHoverTime: 0,
                };
                let _ = unsafe { TrackMouseEvent(&mut tme) };
            }
            if should_redraw {
                invalidate_strip(hwnd, hollow_body);
            }
            // Forward to DefWindowProcW so Windows 11 Snap Layouts hover on HTMAXBUTTON works.
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_NCMOUSELEAVE => {
            let mut should_redraw = false;
            let mut hollow_body = false;
            if let Some(inner) = get_inner(hwnd) {
                hollow_body = inner.hollow_body;
                let mut view = inner.view.borrow_mut();
                view.tracking_nc_leave = false;
                if matches!(view.hover, Hit::Minimize | Hit::Maximize | Hit::CloseGroup) {
                    view.hover = Hit::Nothing;
                    should_redraw = true;
                }
            }
            if should_redraw {
                invalidate_strip(hwnd, hollow_body);
            }
            LRESULT(0)
        }

        WM_ACTIVATE => {
            // SAFETY: read-only foreground query for the diagnostic trace.
            let fg = unsafe { GetForegroundWindow() };
            crate::trace::log(format_args!(
                "WM_ACTIVATE frame={:?} state={} other={:?} fg={:?}",
                hwnd.0,
                wparam.0 & 0xFFFF,
                lparam.0,
                fg.0
            ));
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_NCACTIVATE => {
            // The strip has no non-client area, but its window region keeps DWM from drawing a
            // frame, so DefWindowProc paints the classic resize frame itself on every activation
            // change, right over the strip's edges (a white ring after a click or a resize).
            // lParam -1: update the activation state without repainting any frame.
            unsafe { DefWindowProcW(hwnd, msg, wparam, nc_activate_lparam()) }
        }

        WM_ERASEBKGND => LRESULT(1),

        WM_PAINT => {
            let mut ps = PAINTSTRUCT::default();
            // SAFETY: balanced BeginPaint/EndPaint pair.
            let hdc = unsafe { BeginPaint(hwnd, &mut ps) };
            if let Some(inner) = get_inner(hwnd) {
                let size = client_size(hwnd);
                let dpi = window_dpi(hwnd);
                let maximized = unsafe { IsZoomed(hwnd).as_bool() };
                let border_px = frame_border_px(hwnd, inner.hollow_body, dpi);
                let v = inner.view.borrow();
                if let Some(renderer) = inner.renderer.borrow_mut().as_mut() {
                    renderer.set_hover(v.hover);
                    renderer.set_drop_indicator(v.drop_indicator);
                    renderer.set_slide(v.slide.offsets_px(), v.raised);
                    renderer.draw(
                        hdc,
                        &v.titles,
                        v.active,
                        v.scroll_x,
                        dpi,
                        size,
                        border_px,
                        inner.hollow_body,
                        maximized,
                    );
                }
            }
            let _ = unsafe { EndPaint(hwnd, &ps) };
            LRESULT(0)
        }

        WM_SETTINGCHANGE => {
            if let Some(inner) = get_inner(hwnd) {
                if let Some(renderer) = inner.renderer.borrow_mut().as_mut() {
                    let before = renderer.theme();
                    renderer.refresh_theme();
                    if renderer.theme() != before {
                        crate::trace::log(format_args!(
                            "frame {:?} theme {before:?} -> {:?} (maximized: {})",
                            hwnd.0,
                            renderer.theme(),
                            unsafe { IsZoomed(hwnd).as_bool() }
                        ));
                    }
                }
                invalidate_frame(hwnd, inner.hollow_body);
            }
            // A docked app bar appeared, quit or resized (taskbar, a top bar…): the maximized
            // client area is the work area, so recompute it, or the strip ends up under the bar.
            const SPI_SETWORKAREA: usize = 0x002F;
            // SAFETY: read-only state queries, then a frame-only recompute of this live window.
            unsafe {
                if wparam.0 == SPI_SETWORKAREA
                    && IsZoomed(hwnd).as_bool()
                    && !IsIconic(hwnd).as_bool()
                {
                    crate::trace::log(format_args!("work area changed: refit {:?}", hwnd.0));
                    let _ = SetWindowPos(
                        hwnd,
                        None,
                        0,
                        0,
                        0,
                        0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
                    );
                }
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_ENTERSIZEMOVE => {
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                {
                    let mut view = inner.view.borrow_mut();
                    view.in_size_move = true;
                    view.group_drop = None;
                    hide_inactive_docs(&view);
                }
                raise_group_for_move(hwnd, inner);
            }
            LRESULT(0)
        }

        WM_MOVING => {
            if let Some(inner) = get_inner(hwnd) {
                let moving = inner.view.borrow().in_size_move;
                if moving {
                    if let Some((x, y)) = crate::win::window::cursor_pos() {
                        group_move_step(hwnd, inner, x, y);
                    }
                }
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_EXITSIZEMOVE => {
            if let Some(inner) = get_inner(hwnd) {
                // SAFETY: plain key state query. Esc ends Windows' move loop with the strip put
                // back where it began.
                let cancelled = unsafe { GetAsyncKeyState(VK_ESCAPE.0 as i32) } < 0;
                group_move_end(hwnd, inner, cancelled);
                {
                    let mut view = inner.view.borrow_mut();
                    view.in_size_move = false;
                    view.last_doc_rect = None;
                }
                update_window_region(hwnd, inner);
                sync_active_doc_for(hwnd, inner, None, true);
                invalidate_frame(hwnd, inner.hollow_body);
            }
            LRESULT(0)
        }

        WM_SIZE => on_size(hwnd, msg, wparam, lparam),

        WM_WINDOWPOSCHANGED => {
            // SAFETY: lparam points to WINDOWPOS during WM_WINDOWPOSCHANGED.
            let wp = unsafe { &*(lparam.0 as *const WINDOWPOS) };
            let moved_or_sized =
                (wp.flags & (SWP_NOMOVE | SWP_NOSIZE)) != (SWP_NOMOVE | SWP_NOSIZE);
            if moved_or_sized {
                if let Some(inner) = get_inner(hwnd) {
                    update_window_region(hwnd, inner);
                    sync_active_doc_for(hwnd, inner, None, false);
                }
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_DPICHANGED => {
            let new_dpi = (wparam.0 & 0xFFFF) as u32;
            // SAFETY: lparam points to Windows' suggested RECT for the new monitor DPI.
            let suggested = unsafe { *(lparam.0 as *const RECT) };
            let _ = unsafe {
                SetWindowPos(
                    hwnd,
                    None,
                    suggested.left,
                    suggested.top,
                    suggested.right - suggested.left,
                    suggested.bottom - suggested.top,
                    SWP_NOZORDER | SWP_NOACTIVATE,
                )
            };
            if let Some(inner) = get_inner(hwnd) {
                update_window_region(hwnd, inner);
                sync_active_doc_for(hwnd, inner, Some(new_dpi.max(1)), true);
                invalidate_frame(hwnd, inner.hollow_body);
            }
            LRESULT(0)
        }

        WM_DISPLAYCHANGE => on_displaychange(hwnd, msg, wparam, lparam),

        WM_MOUSEMOVE => on_mousemove(hwnd, msg, wparam, lparam),

        WM_TIMER => on_timer(hwnd, msg, wparam, lparam),

        WM_MOUSELEAVE => {
            let mut should_redraw = false;
            let mut hollow_body = false;
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                hollow_body = inner.hollow_body;
                let mut view = inner.view.borrow_mut();
                view.tracking_leave = false;
                if view.hover != Hit::Nothing {
                    view.hover = Hit::Nothing;
                    should_redraw = true;
                }
            }
            if should_redraw {
                invalidate_strip(hwnd, hollow_body);
            }
            LRESULT(0)
        }

        WM_MOUSEWHEEL => on_mousewheel(hwnd, msg, wparam, lparam),

        WM_MOUSEACTIVATE => {
            // A strip is never activated by a click (see WS_EX_NOACTIVATE at creation): all
            // strips share this thread, and activating one raises it above the strip the user
            // actually clicked. The Office document keeps the keyboard; every strip action that
            // needs a document in front activates that document itself. Tab drags still get
            // their mouse capture while the button is held.
            crate::trace::log(format_args!(
                "MOUSEACTIVATE frame={:?} fg={:?} -> NOACTIVATE",
                hwnd.0,
                click_foreground().0
            ));
            LRESULT(MA_NOACTIVATE as isize)
        }

        WM_LBUTTONDOWN => on_lbuttondown(hwnd, msg, wparam, lparam),

        WM_LBUTTONUP => on_lbuttonup(hwnd, msg, wparam, lparam),

        WM_CAPTURECHANGED => {
            if let Some(inner) = get_inner(hwnd) {
                let (aborted_tear_off, need_redraw) = {
                    let mut v = inner.view.borrow_mut();
                    v.pressed_hit = None;
                    let drag = v.drag_tab.take();
                    let tear_off = drag.and_then(|d| d.tear_off);
                    if drag.is_some() && !v.slide.is_settled(None) {
                        // Capture lost mid-drag: let the tabs settle instead of freezing.
                        v.slide_tick = None;
                        let _ = unsafe { SetTimer(Some(hwnd), TIMER_SLIDE, SLIDE_FRAME_MS, None) };
                    }
                    let had_drop = v.drop_indicator.take().is_some();
                    let had_hover = v.hover != Hit::Nothing;
                    if had_hover {
                        v.hover = Hit::Nothing;
                    }
                    (tear_off, had_drop || had_hover)
                };
                if aborted_tear_off.is_some() {
                    // Capture lost mid-drag (a dialog, Alt+Tab): the group stays where it is and
                    // is not dropped on a strip that happens to be under the cursor.
                    let (sx, sy) = cursor_screen(hwnd, 0, 0);
                    inner.queue.borrow_mut().push_back(FrameMsg::EndTearOff {
                        screen_x: sx,
                        screen_y: sy,
                        drop: false,
                    });
                }
                if need_redraw {
                    invalidate_strip(hwnd, inner.hollow_body);
                }
            }
            LRESULT(0)
        }

        WM_MBUTTONDOWN => {
            if reroute_stray_click(hwnd, msg, wparam) {
                return LRESULT(0);
            }
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                let (x, y) = lparam_xy(lparam);
                let (w, _) = client_size(hwnd);
                let dpi = window_dpi(hwnd);
                let (tab_count, scroll_x) = {
                    let v = inner.view.borrow();
                    (v.titles.len(), v.scroll_x)
                };
                let hit = layout::hit_test_scrolled(w, tab_count, dpi, scroll_x, x, y);
                if let Some(fmsg) = hit_to_msg(hit, true) {
                    inner.queue.borrow_mut().push_back(fmsg);
                }
            }
            LRESULT(0)
        }

        WM_RBUTTONUP => {
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
            }
            let (x, y) = lparam_xy(lparam);
            // Read tab hit and drop the RefCell borrow BEFORE TrackPopupMenu, which runs a
            // nested modal message loop that synchronously re-enters wndproc.
            let target = get_inner(hwnd).and_then(|inner| {
                let (w, _) = client_size(hwnd);
                let dpi = window_dpi(hwnd);
                let view = inner.view.borrow();
                let hit = layout::hit_test_scrolled(w, view.titles.len(), dpi, view.scroll_x, x, y);
                match hit {
                    Hit::Tab(i) | Hit::TabClose(i) if i < view.titles.len() => Some(Some(i)),
                    // Empty strip space: only the group-wide entry.
                    Hit::Nothing | Hit::Caption => Some(None),
                    _ => None,
                }
            });
            if let Some(tab) = target {
                let mut pt = POINT { x, y };
                // SAFETY: converts client point to screen coordinates for TrackPopupMenu.
                if unsafe { ClientToScreen(hwnd, &mut pt).as_bool() } {
                    show_strip_menu(hwnd, tab, pt);
                }
            }
            LRESULT(0)
        }

        // Empty strip space is reported as the caption (so it drags the group), which makes a
        // right-click there non-client: offer the group menu instead of the system menu.
        WM_NCRBUTTONUP if wparam.0 as u32 == HTCAPTION => {
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
            }
            let (x, y) = lparam_xy(lparam);
            show_strip_menu(hwnd, None, POINT { x, y });
            LRESULT(0)
        }

        WM_CLOSE => {
            if let Some(inner) = get_inner(hwnd) {
                inner.queue.borrow_mut().push_back(FrameMsg::CloseGroup);
            }
            LRESULT(0)
        }

        WM_NCDESTROY => {
            let _ = unsafe { KillTimer(Some(hwnd), TIMER_TOOLTIP) };
            // SAFETY: reclaim the raw Rc stored during WM_NCCREATE and clear GWLP_USERDATA.
            let ptr =
                unsafe { GetWindowLongPtrW(hwnd, GWLP_USERDATA) } as usize as *const FrameInner;
            unsafe { SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0) };
            if !ptr.is_null() {
                unsafe {
                    let inner = Rc::from_raw(ptr);
                    inner.tooltip.borrow_mut().destroy();
                    drop(inner);
                }
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        _ => unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) },
    }
}
