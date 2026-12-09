use super::*;
use windows::Win32::Graphics::Gdi::{GetUpdateRect, ValidateRect};

/// A lone tab torn off its strip drags its own frame: the move runs synchronously on this
/// thread and re-enters the window procedure (`WM_WINDOWPOSCHANGED`), which must not find
/// the view still borrowed.
#[test]
fn dragging_a_lone_tab_moves_its_own_frame() {
    let frame = Frame::create(AppKind::Word).expect("frame window");
    frame.inner.view.borrow_mut().drag_tab = Some(TabDrag {
        index: 0,
        start_x: 0,
        start_y: 0,
        grab_dx: 0,
        active: true,
        tear_off: None,
        tear_off_requested: true,
    });
    assert!(frame.attach_tear_off_drag(frame.hwnd, 0, 0));
    let (x, y) = (40i32, 30i32);
    let (sx, sy) = cursor_screen(frame.hwnd, x, y);
    // SAFETY: synchronous message to a window this test thread owns.
    unsafe {
        SendMessageW(
            frame.hwnd,
            WM_MOUSEMOVE,
            Some(WPARAM(0x0001)),
            Some(LPARAM(((y << 16) | (x & 0xFFFF)) as isize)),
        );
    }
    let r = crate::win::window::get_rect(frame.hwnd).expect("frame rect");
    assert_eq!((r.left, r.top), (sx, sy));
    assert!(matches!(
        frame.inner.queue.borrow().back(),
        Some(FrameMsg::TearOffMoved { .. })
    ));
}

#[test]
fn only_a_lone_tab_carries_its_window_and_only_past_the_threshold() {
    assert!(!lone_tab_carries_window(1, 5, -5, 6));
    assert!(lone_tab_carries_window(1, 6, 0, 6));
    assert!(lone_tab_carries_window(1, 0, -6, 6));
    assert!(
        !lone_tab_carries_window(2, 40, 40, 6),
        "several tabs reorder / tear off"
    );
}

/// Like Chrome: dragging the only tab, even within the strip, hands the move to Windows'
/// move loop (as a drag by the empty area does) instead of waiting for a tear-off.
#[test]
fn dragging_the_only_tab_within_the_strip_moves_the_window() {
    let frame = shown_frame(AppKind::Word, -37_000, -37_000);
    frame.set_tabs(vec!["A".into()], Some(0));
    frame.inner.view.borrow_mut().drag_tab = Some(TabDrag {
        index: 0,
        start_x: 20,
        start_y: 4,
        grab_dx: 0,
        active: false,
        tear_off: None,
        tear_off_requested: false,
    });
    let (x, y) = (20i32, 4 + layout::scale(6, frame.dpi()));
    // SAFETY: synchronous message to a window this test thread owns.
    unsafe {
        SendMessageW(
            frame.hwnd,
            WM_MOUSEMOVE,
            Some(WPARAM(0x0001)),
            Some(LPARAM(((y << 16) | (x & 0xFFFF)) as isize)),
        );
    }
    assert!(frame.inner.view.borrow().drag_tab.is_none());
    assert!(!frame
        .drain_msgs()
        .iter()
        .any(|m| matches!(m, FrameMsg::BeginTearOff { .. })));
}

/// A shown frame of `app` with two tabs, off every monitor at `(left, top)` so the test
/// flashes nothing on screen. Frames created later sit above it in z-order.
fn shown_frame(app: AppKind, left: i32, top: i32) -> Frame {
    let frame = Frame::create(app).expect("frame window");
    frame.set_geometry(Rect {
        left,
        top,
        right: left + 800,
        bottom: top + 600,
    });
    frame.set_tabs(vec!["A".into(), "B".into()], Some(0));
    frame.show();
    frame
}

fn on_strip(frame: &Frame) -> (i32, i32) {
    let r = frame.rect().unwrap();
    (
        r.left + 20,
        r.top + layout::scale(layout::STRIP_HEIGHT_DIP, frame.dpi()) / 2,
    )
}

/// Moving a strip by its empty area over another strip of the app shows the drop slot
/// there; letting go asks the host to fold the whole group into that strip's group.
#[test]
fn moving_a_strip_over_another_strip_of_the_app_drops_the_group_there() {
    let target = shown_frame(AppKind::Word, -25_000, -25_000);
    let mover = shown_frame(AppKind::Word, -24_000, -24_000);
    let (x, y) = on_strip(&target);

    group_move_step(mover.hwnd, &mover.inner, x, y);
    assert_eq!(target.inner.view.borrow().drop_indicator, Some(0));

    group_move_end(mover.hwnd, &mover.inner, false);
    assert_eq!(target.inner.view.borrow().drop_indicator, None);
    assert_eq!(
        mover.drain_msgs(),
        vec![FrameMsg::DropGroupOn {
            target: target.hwnd,
            slot: 0
        }]
    );
}

#[test]
fn moving_a_strip_on_past_another_strip_takes_the_drop_slot_away() {
    let target = shown_frame(AppKind::Word, -27_000, -27_000);
    let mover = shown_frame(AppKind::Word, -26_000, -26_000);
    let (x, y) = on_strip(&target);

    group_move_step(mover.hwnd, &mover.inner, x, y);
    group_move_step(mover.hwnd, &mover.inner, x, y + 400);
    assert_eq!(target.inner.view.borrow().drop_indicator, None);

    group_move_end(mover.hwnd, &mover.inner, false);
    assert_eq!(mover.drain_msgs(), vec![FrameMsg::SelectTab(0)]);
}

/// Esc puts the strip back where the move started: nothing is merged.
#[test]
fn a_cancelled_strip_move_drops_nothing() {
    let target = shown_frame(AppKind::Word, -29_000, -29_000);
    let mover = shown_frame(AppKind::Word, -28_000, -28_000);
    let (x, y) = on_strip(&target);

    group_move_step(mover.hwnd, &mover.inner, x, y);
    group_move_end(mover.hwnd, &mover.inner, true);

    assert_eq!(target.inner.view.borrow().drop_indicator, None);
    assert!(mover.drain_msgs().is_empty());
}

/// Like Chrome: a group moved by its strip comes to the front for the move, document too.
#[test]
fn moving_a_strip_brings_its_group_to_the_front() {
    let other = shown_frame(AppKind::Word, -35_000, -35_000);
    let doc = shown_frame(AppKind::Word, -34_000, -34_000);
    let mover = shown_frame(AppKind::Word, -34_500, -34_500);
    mover.inner.view.borrow_mut().active_doc = Some(doc.hwnd);
    crate::win::window::place_above(other.hwnd, mover.hwnd);

    raise_group_for_move(mover.hwnd, &mover.inner);

    use crate::win::window::higher_in_zorder;
    assert_eq!(higher_in_zorder(doc.hwnd, other.hwnd), doc.hwnd);
    assert_eq!(higher_in_zorder(mover.hwnd, other.hwnd), mover.hwnd);
}

/// Let go anywhere but on another strip, the moved group's document takes the focus.
#[test]
fn a_strip_move_ending_off_any_strip_focuses_its_document() {
    let mover = shown_frame(AppKind::Word, -36_000, -36_000);

    group_move_end(mover.hwnd, &mover.inner, false);

    assert_eq!(mover.drain_msgs(), vec![FrameMsg::SelectTab(0)]);
}

/// A display change leaves a group hanging past a screen edge where the user put it (its
/// strip still in reach), like a dropped one.
#[test]
fn a_display_change_leaves_a_group_hanging_past_the_edge_where_it_is() {
    let monitors = crate::win::discover::display_monitors();
    let Some(&m) = monitors.first() else {
        return;
    };
    let frame = Frame::create(AppKind::Word).expect("frame window");
    // Never shown, so nothing flashes on screen; half of it past the monitor's right edge.
    let hanging = Rect {
        left: m.right - 400,
        top: m.top + 100,
        right: m.right + 400,
        bottom: m.top + 700,
    };
    frame.set_geometry(hanging);
    // SAFETY: synchronous message to a window this test thread owns.
    unsafe { SendMessageW(frame.hwnd, WM_DISPLAYCHANGE, None, None) };
    assert_eq!(frame.rect(), Some(hanging));
}

/// Activating or deactivating the strip (a click on it, its move/size loop) still goes
/// through, without Windows repainting a classic resize frame over the strip's edges (it
/// showed as a 13 px white ring around the strip on a 125% monitor; checked on screen).
#[test]
fn activation_changes_go_through_without_a_frame_repaint() {
    let frame = shown_frame(AppKind::Word, -39_000, -39_000);
    assert_eq!(nc_activate_lparam(), LPARAM(-1));
    for active in [1usize, 0] {
        // SAFETY: synchronous message to a window this test thread owns.
        let r = unsafe {
            SendMessageW(
                frame.hwnd,
                WM_NCACTIVATE,
                Some(WPARAM(active)),
                Some(LPARAM(0)),
            )
        };
        assert_ne!(
            r.0, 0,
            "WM_NCACTIVATE({active}) must let the change proceed"
        );
    }
}

/// A press on the empty strip of a group behind another brings it to the front at once,
/// and a click (no move) then hands the focus to its document.
#[test]
fn clicking_the_empty_strip_brings_the_group_forward_and_focuses_its_document() {
    let other = shown_frame(AppKind::Word, -37_000, -37_000);
    let doc = shown_frame(AppKind::Word, -36_500, -36_500);
    let clicked = shown_frame(AppKind::Word, -36_800, -36_800);
    clicked.inner.view.borrow_mut().active_doc = Some(doc.hwnd);
    crate::win::window::place_above(other.hwnd, clicked.hwnd);

    caption_pressed(clicked.hwnd, &clicked.inner);
    use crate::win::window::higher_in_zorder;
    assert_eq!(higher_in_zorder(clicked.hwnd, other.hwnd), clicked.hwnd);
    assert_eq!(higher_in_zorder(doc.hwnd, other.hwnd), doc.hwnd);

    caption_released(&clicked.inner);
    assert_eq!(clicked.drain_msgs(), vec![FrameMsg::SelectTab(0)]);
}

/// After a real move the move loop's own end already decided (focus or drop): the release
/// adds nothing.
#[test]
fn releasing_after_a_strip_move_adds_no_second_action() {
    let mover = shown_frame(AppKind::Word, -38_000, -38_000);
    caption_pressed(mover.hwnd, &mover.inner);
    group_move_end(mover.hwnd, &mover.inner, false);
    caption_released(&mover.inner);
    assert_eq!(mover.drain_msgs(), vec![FrameMsg::SelectTab(0)]);
}

#[test]
fn a_strip_of_another_app_takes_no_group_drop() {
    let target = shown_frame(AppKind::Excel, -31_000, -31_000);
    let mover = shown_frame(AppKind::Word, -30_000, -30_000);
    let (x, y) = on_strip(&target);

    group_move_step(mover.hwnd, &mover.inner, x, y);

    assert_eq!(target.inner.view.borrow().drop_indicator, None);
}

fn is_invalid(frame: &Frame) -> bool {
    // SAFETY: read-only paint-state query on a window this test thread owns.
    unsafe { GetUpdateRect(frame.hwnd, None, false) }.as_bool()
}

/// The document is dragged by its title bar and the strip rides along on every mouse
/// move: a move alone keeps what is drawn (DWM moves the pixels), only a new size repaints.
#[test]
fn moving_the_group_without_resizing_repaints_nothing() {
    let frame = shown_frame(AppKind::Word, -37_000, -37_000);
    // SAFETY: plain paint-state call on a window this test thread owns.
    let _ = unsafe { ValidateRect(Some(frame.hwnd), None) };

    frame.move_group_to(
        Rect {
            left: -36_900,
            top: -36_950,
            right: -36_100,
            bottom: -36_350,
        },
        true,
    );
    assert!(!is_invalid(&frame));

    frame.move_group_to(
        Rect {
            left: -36_900,
            top: -36_950,
            right: -36_000,
            bottom: -36_350,
        },
        true,
    );
    assert!(is_invalid(&frame));
}

fn tearing_off_frame() -> Frame {
    let frame = Frame::create(AppKind::Word).expect("frame window");
    frame.inner.view.borrow_mut().drag_tab = Some(TabDrag {
        index: 0,
        start_x: 0,
        start_y: 0,
        grab_dx: 0,
        active: true,
        tear_off: None,
        tear_off_requested: true,
    });
    assert!(frame.attach_tear_off_drag(frame.hwnd, 0, 0));
    frame
}

fn send_mouse_move(frame: &Frame, x: i32, y: i32) {
    // SAFETY: synchronous message to a window this test thread owns.
    unsafe {
        SendMessageW(
            frame.hwnd,
            WM_MOUSEMOVE,
            Some(WPARAM(0x0001)),
            Some(LPARAM(((y << 16) | (x & 0xFFFF)) as isize)),
        );
    }
}

/// A lost capture (a dialog, Alt+Tab) ends the drag where it is, never as a drop.
#[test]
fn losing_the_capture_mid_tear_off_ends_the_drag_without_a_drop() {
    let frame = tearing_off_frame();
    // SAFETY: synchronous message to a window this test thread owns.
    unsafe {
        SendMessageW(frame.hwnd, WM_CAPTURECHANGED, None, None);
    }
    assert!(matches!(
        frame.inner.queue.borrow().back(),
        Some(FrameMsg::EndTearOff { drop: false, .. })
    ));
}

/// Moving the window under a still cursor makes Windows send another `WM_MOUSEMOVE`
/// at the same point: that is not a drag step.
#[test]
fn a_still_cursor_reports_the_tear_off_position_once() {
    TEST_CURSOR.with(|c| c.set(Some((1_234, 567))));
    let frame = tearing_off_frame();
    send_mouse_move(&frame, 40, 30);
    frame.inner.queue.borrow_mut().clear();
    send_mouse_move(&frame, 40, 30);
    assert!(frame.inner.queue.borrow().is_empty());
}

#[test]
fn detach_is_offered_only_when_the_group_has_another_tab() {
    let lone = strip_menu_items(Some(0), 1, false);
    assert_eq!(
        lone[0],
        (CMD_DETACH, false),
        "a lone tab already is its own group"
    );
    let two = strip_menu_items(Some(1), 2, true);
    assert_eq!(two, vec![(CMD_DETACH, true), (CMD_MERGE_ALL, true)]);
    // Right-click on the empty strip: no tab to detach.
    assert_eq!(
        strip_menu_items(None, 3, false),
        vec![(CMD_MERGE_ALL, false)]
    );
}

#[test]
fn higher_in_zorder_picks_whichever_window_is_above() {
    let a = Frame::create(AppKind::Word).expect("frame window");
    let b = Frame::create(AppKind::Word).expect("frame window");
    crate::win::window::place_above(a.hwnd, b.hwnd);
    assert_eq!(crate::win::window::higher_in_zorder(a.hwnd, b.hwnd), a.hwnd);
    assert_eq!(crate::win::window::higher_in_zorder(b.hwnd, a.hwnd), a.hwnd);
    crate::win::window::place_above(b.hwnd, a.hwnd);
    assert_eq!(crate::win::window::higher_in_zorder(a.hwnd, b.hwnd), b.hwnd);
}

#[test]
fn window_class_names_are_distinct_per_app() {
    assert_eq!(window_class_name(AppKind::Word), "OffTabFrameWord");
    assert_eq!(window_class_name(AppKind::Excel), "OffTabFrameExcel");
    assert_eq!(window_class_name(AppKind::PowerPoint), "OffTabFramePpt");
}

#[test]
fn left_click_maps_every_control_hit_to_frame_msg() {
    assert_eq!(hit_to_msg(Hit::Tab(2), false), Some(FrameMsg::SelectTab(2)));
    assert_eq!(
        hit_to_msg(Hit::TabClose(1), false),
        Some(FrameMsg::CloseTab(1))
    );
    assert_eq!(hit_to_msg(Hit::NewTab, false), Some(FrameMsg::NewTab));
    assert_eq!(hit_to_msg(Hit::Minimize, false), Some(FrameMsg::Minimize));
    assert_eq!(
        hit_to_msg(Hit::Maximize, false),
        Some(FrameMsg::ToggleMaximize)
    );
    assert_eq!(
        hit_to_msg(Hit::CloseGroup, false),
        Some(FrameMsg::CloseGroup)
    );
    assert_eq!(hit_to_msg(Hit::Caption, false), None);
    assert_eq!(hit_to_msg(Hit::Nothing, false), None);
}

#[test]
fn middle_click_closes_tab_only_on_tab_or_tab_close() {
    assert_eq!(hit_to_msg(Hit::Tab(0), true), Some(FrameMsg::CloseTab(0)));
    assert_eq!(
        hit_to_msg(Hit::TabClose(3), true),
        Some(FrameMsg::CloseTab(3))
    );
    assert_eq!(hit_to_msg(Hit::NewTab, true), None);
    assert_eq!(hit_to_msg(Hit::Minimize, true), None);
    assert_eq!(hit_to_msg(Hit::Maximize, true), None);
    assert_eq!(hit_to_msg(Hit::CloseGroup, true), None);
    assert_eq!(hit_to_msg(Hit::Caption, true), None);
    assert_eq!(hit_to_msg(Hit::Nothing, true), None);
}

#[test]
fn menu_cmd_to_msg_maps_detach_merge_and_cancel() {
    assert_eq!(menu_cmd_to_msg(CMD_DETACH, 2), Some(FrameMsg::Detach(2)));
    assert_eq!(menu_cmd_to_msg(CMD_MERGE_ALL, 0), Some(FrameMsg::MergeAll));
    assert_eq!(menu_cmd_to_msg(0, 0), None);
    assert_eq!(menu_cmd_to_msg(99, 0), None);
}

#[test]
fn moved_index_follows_a_drag_reorder() {
    // [A B C D], A dragged to slot 2 -> [B C A D]
    assert_eq!(
        (0..4).map(|i| moved_index(i, 0, 2)).collect::<Vec<_>>(),
        vec![2, 0, 1, 3]
    );
    // [A B C D], D dragged to slot 1 -> [A D B C]
    assert_eq!(
        (0..4).map(|i| moved_index(i, 3, 1)).collect::<Vec<_>>(),
        vec![0, 2, 3, 1]
    );
}

#[test]
fn refocus_after_click_only_for_buttons_that_do_not_focus_a_document() {
    assert!(needs_refocus_after_click(Hit::NewTab));
    assert!(needs_refocus_after_click(Hit::TabClose(0)));
    assert!(needs_refocus_after_click(Hit::TabClose(3)));
    assert!(needs_refocus_after_click(Hit::ScrollLeft));
    assert!(needs_refocus_after_click(Hit::ScrollRight));
    // A tab click activates its document; `—` / `□` / `×` (group) handle focus themselves.
    assert!(!needs_refocus_after_click(Hit::Tab(0)));
    assert!(!needs_refocus_after_click(Hit::Minimize));
    assert!(!needs_refocus_after_click(Hit::Maximize));
    assert!(!needs_refocus_after_click(Hit::CloseGroup));
    assert!(!needs_refocus_after_click(Hit::Caption));
    assert!(!needs_refocus_after_click(Hit::Nothing));
}

#[test]
fn valid_frame_rect_rejects_minimized_sentinel_and_accepts_left_monitor() {
    assert!(!is_valid_frame_rect(Rect {
        left: -32_000,
        top: -32_000,
        right: -32_000,
        bottom: -32_000,
    }));
    assert!(!is_valid_frame_rect(Rect {
        left: -32_000,
        top: -31_932,
        right: -32_000,
        bottom: -31_931,
    }));
    assert!(!is_valid_frame_rect(Rect {
        left: 0,
        top: 0,
        right: 100,
        bottom: 50,
    }));
    assert!(is_valid_frame_rect(Rect {
        left: 0,
        top: 0,
        right: 1920,
        bottom: 1080,
    }));
    assert!(is_valid_frame_rect(Rect {
        left: -1680,
        top: 0,
        right: 0,
        bottom: 1050,
    }));
}
