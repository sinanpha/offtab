use super::*;
use offtab_core::layout::Rect;
use offtab_core::model::Tab;
use offtab_core::style::WindowStyles;

fn tab(hwnd: isize, title: &str) -> Tab {
    Tab {
        hwnd,
        title: title.into(),
        path: None,
        original: WindowStyles::default(),
        original_rect: Rect::default(),
    }
}

/// Adds a tab (odd fake handle, never a valid HWND) to `kind`'s most recent group.
fn add(app: &mut App, kind: AppKind, hwnd: isize, title: &str) -> GroupId {
    app.model.add(kind, tab(hwnd, title)).unwrap()
}

#[test]
fn close_tab_does_not_remove_tab_from_model_immediately() {
    let mut app = App::new(true, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 123_456_789, "Doc1.docx - Word");
    app.handle(g, FrameMsg::CloseTab(0));
    // Tab must remain until EVENT_OBJECT_DESTROY confirms Office actually closed it.
    assert_eq!(app.model.group(g).unwrap().tabs.len(), 1);
}

#[test]
fn select_tab_updates_active_tab_in_model() {
    let mut app = App::new(true, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 101, "A.docx - Word");
    add(&mut app, AppKind::Word, 103, "B.docx - Word");
    assert_eq!(app.model.group(g).unwrap().active, Some(0));
    app.handle(g, FrameMsg::SelectTab(1));
    assert_eq!(app.model.group(g).unwrap().active, Some(1));
}

#[test]
fn ctrl_tab_cycles_through_the_group_and_wraps() {
    let mut app = App::new(true, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 101, "A - Word");
    add(&mut app, AppKind::Word, 103, "B - Word");
    add(&mut app, AppKind::Word, 105, "C - Word");
    let active = |app: &App| app.model.group(g).unwrap().active;
    let cycle = |app: &mut App, forward| {
        app.handle_ipc_event(IpcEvent::Client(ClientMsg::CycleTab { hwnd: 101, forward }))
    };
    cycle(&mut app, true);
    assert_eq!(active(&app), Some(1));
    cycle(&mut app, true);
    cycle(&mut app, true);
    assert_eq!(active(&app), Some(0), "wraps past the last tab");
    cycle(&mut app, false);
    assert_eq!(active(&app), Some(2), "Ctrl+Shift+Tab wraps backwards");
    // Unknown window: nothing happens.
    app.handle_ipc_event(IpcEvent::Client(ClientMsg::CycleTab {
        hwnd: 999,
        forward: true,
    }));
    assert_eq!(active(&app), Some(2));
}

#[test]
fn ctrl_tab_stays_within_the_tabs_own_group() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 101, "A - Word");
    add(&mut app, AppKind::Word, 103, "B - Word");
    add(&mut app, AppKind::Word, 105, "C - Word");
    let g2 = app.model.split_off(105).unwrap();
    app.handle_ipc_event(IpcEvent::Client(ClientMsg::CycleTab {
        hwnd: 101,
        forward: true,
    }));
    assert_eq!(app.model.group(g1).unwrap().active, Some(1));
    app.handle_ipc_event(IpcEvent::Client(ClientMsg::CycleTab {
        hwnd: 103,
        forward: true,
    }));
    assert_eq!(
        app.model.group(g1).unwrap().active,
        Some(0),
        "wraps inside group 1"
    );
    assert_eq!(app.model.group(g2).unwrap().tabs[0].hwnd, 105);
}

#[test]
fn close_group_does_not_drop_tabs_until_windows_actually_close_and_prune_clears_dead() {
    let mut app = App::new(true, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 123_456_789, "Dirty.docx - Word");
    app.handle(g, FrameMsg::CloseGroup);
    // CloseGroup only posts WM_CLOSE; it does not immediately strip the model.
    assert_eq!(app.model.group(g).unwrap().tabs.len(), 1);
    // Once the window is gone (!IsWindow), prune_closed_tabs drops the tab and group.
    app.prune_closed_tabs();
    assert!(app.model.group(g).is_none());
}

#[test]
fn a_group_emptied_by_pruning_remembers_where_it_was() {
    let mut app = App::new(true, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 123_456_791, "Gone.docx - Word");
    let rect = Rect {
        left: -20_000,
        top: -20_000,
        right: -19_200,
        bottom: -19_400,
    };
    app.frames.insert(g, Frame::create(AppKind::Word).unwrap());
    app.frames[&g].set_geometry(rect);
    // The window is gone (!IsWindow) without any event having said so.
    app.prune_closed_tabs();
    assert!(app.model.group(g).is_none());
    assert!(!app.frames.contains_key(&g));
    assert_eq!(
        app.persisted.groups.get(&AppKind::Word).map(|g| g.rect),
        Some(rect)
    );
}

#[test]
fn destroyed_event_removes_tab_and_orphan_without_touching_dead_handle() {
    let mut persisted = PersistedState::default();
    persisted.orphans.push(state::Orphan {
        hwnd: 123_456_789,
        original: WindowStyles::default(),
        original_rect: Rect::default(),
    });
    let mut app = App::new(true, persisted);
    let g = add(&mut app, AppKind::Word, 123_456_789, "Gone.docx - Word");
    app.handle_watch_event(WatchEvent::Destroyed(HWND(123_456_789 as *mut c_void)));
    assert!(app.model.group(g).is_none());
    assert!(app.persisted.orphans.is_empty());
}

#[test]
fn appeared_event_does_not_duplicate_existing_tab() {
    let mut app = App::new(true, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 123_456_789, "Existing.docx - Word");
    app.handle_watch_event(WatchEvent::Appeared(HWND(123_456_789 as *mut c_void)));
    assert_eq!(app.model.group(g).unwrap().tabs.len(), 1);
}

#[test]
fn is_ppt_slideshow_class_matches_screen_class() {
    assert!(is_ppt_slideshow_class("screenClass"));
    assert!(!is_ppt_slideshow_class("PPTFrameClass"));
    assert!(!is_ppt_slideshow_class(""));
}

#[test]
fn multi_app_groups_stay_isolated_across_word_excel_and_powerpoint() {
    let mut app = App::new(true, PersistedState::default());
    let word = add(&mut app, AppKind::Word, 101, "W1.docx - Word");
    add(&mut app, AppKind::Word, 103, "W2.docx - Word");
    let excel = add(&mut app, AppKind::Excel, 201, "E1.xlsx - Excel");
    add(&mut app, AppKind::Excel, 203, "E2.xlsx - Excel");
    let ppt = add(&mut app, AppKind::PowerPoint, 301, "P1.pptx - PowerPoint");

    // Switching in Word must not disturb Excel or PowerPoint.
    app.handle(word, FrameMsg::SelectTab(1));
    assert_eq!(app.model.group(word).unwrap().active, Some(1));
    assert_eq!(app.model.group(excel).unwrap().active, Some(0));
    assert_eq!(app.model.group(ppt).unwrap().active, Some(0));
    assert_eq!(app.model.group_ids(), vec![word, excel, ppt]);
}

#[test]
fn ppt_slideshow_suspend_and_resume_preserves_other_apps() {
    let mut app = App::new(true, PersistedState::default());
    let word = add(&mut app, AppKind::Word, 101, "W1.docx - Word");
    let excel = add(&mut app, AppKind::Excel, 201, "E1.xlsx - Excel");
    add(&mut app, AppKind::PowerPoint, 301, "P1.pptx - PowerPoint");

    app.suspend_powerpoint_for_slideshow();
    assert!(app.ppt_slideshow_suspended);
    assert_eq!(app.ppt_suspended_hwnds, vec![301]);
    assert_eq!(app.ppt_suspended_active, vec![301]);
    // Word and Excel groups stay completely untouched.
    assert_eq!(app.model.group(word).unwrap().active, Some(0));
    assert_eq!(app.model.group(excel).unwrap().active, Some(0));

    app.resume_powerpoint_after_slideshow();
    assert!(!app.ppt_slideshow_suspended);
    assert!(app.ppt_suspended_hwnds.is_empty());
    assert_eq!(app.model.group(word).unwrap().active, Some(0));
    assert_eq!(app.model.group(excel).unwrap().active, Some(0));
}

#[test]
fn ppt_slideshow_suspends_every_powerpoint_group() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::PowerPoint, 301, "P1.pptx - PowerPoint");
    add(&mut app, AppKind::PowerPoint, 303, "P2.pptx - PowerPoint");
    add(&mut app, AppKind::PowerPoint, 305, "P3.pptx - PowerPoint");
    let g2 = app.model.split_off(305).unwrap();
    app.model.activate(303);

    app.suspend_powerpoint_for_slideshow();
    let mut hwnds = app.ppt_suspended_hwnds.clone();
    hwnds.sort_unstable();
    assert_eq!(hwnds, vec![301, 303, 305]);
    let mut active = app.ppt_suspended_active.clone();
    active.sort_unstable();
    assert_eq!(active, vec![303, 305], "the active tab of each group");

    app.resume_powerpoint_after_slideshow();
    assert!(!app.ppt_slideshow_suspended);
    assert!(app.ppt_suspended_active.is_empty());
    assert_eq!(app.model.groups_of(AppKind::PowerPoint), vec![g1, g2]);
}

#[test]
fn ipc_client_lifecycle_tracks_hello_bye_and_crash_exit() {
    let mut app = App::new(false, PersistedState::default());
    assert!(!app.ever_had_ipc_client());
    assert!(!app.has_ipc_clients());

    app.handle_ipc_event(IpcEvent::Client(ClientMsg::Hello {
        pid: 1001,
        app: AppKind::Word,
    }));
    app.handle_ipc_event(IpcEvent::Client(ClientMsg::Hello {
        pid: 2002,
        app: AppKind::Excel,
    }));
    assert!(app.ever_had_ipc_client());
    assert!(app.has_ipc_clients());

    app.handle_ipc_event(IpcEvent::Client(ClientMsg::Bye { pid: 1001 }));
    assert!(app.has_ipc_clients());

    app.handle_ipc_event(IpcEvent::ProcessExited {
        pid: 2002,
        app: AppKind::Excel,
    });
    assert!(!app.has_ipc_clients());
}

#[test]
fn an_add_in_reconnecting_before_its_old_pipe_closes_stays_connected() {
    let mut app = App::new(false, PersistedState::default());
    let hello = || {
        IpcEvent::Client(ClientMsg::Hello {
            pid: 1001,
            app: AppKind::Word,
        })
    };
    app.handle_ipc_event(hello());
    // The new pipe's hello arrives before the old pipe is seen closing.
    app.handle_ipc_event(hello());
    app.handle_ipc_event(IpcEvent::ClientDisconnected {
        pid: 1001,
        app: AppKind::Word,
    });
    assert!(app.has_ipc_clients());
    app.handle_ipc_event(IpcEvent::Client(ClientMsg::Bye { pid: 1001 }));
    assert!(!app.has_ipc_clients());
    // A process that exits takes every connection of its with it.
    app.handle_ipc_event(hello());
    app.handle_ipc_event(hello());
    app.handle_ipc_event(IpcEvent::ProcessExited {
        pid: 1001,
        app: AppKind::Word,
    });
    assert!(!app.has_ipc_clients());
}

#[test]
fn an_add_in_activation_switches_to_that_tab_only_when_it_is_not_shown_yet() {
    let mut app = App::new(false, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 1101, "A.docx - Word");
    add(&mut app, AppKind::Word, 1103, "B.docx - Word");
    app.model.activate(1101);
    app.handle_ipc_event(IpcEvent::Client(ClientMsg::WindowActivated { hwnd: 1103 }));
    assert_eq!(app.active_doc(g), Some(HWND(1103 as *mut c_void)));
    app.handle_ipc_event(IpcEvent::Client(ClientMsg::WindowActivated { hwnd: 1103 }));
    assert_eq!(app.active_doc(g), Some(HWND(1103 as *mut c_void)));
    assert_eq!(app.model.recent_group(AppKind::Word), Some(g));
}

#[test]
fn ipc_title_changed_updates_tab_title_and_path() {
    let mut app = App::new(false, PersistedState::default());
    add(&mut app, AppKind::Word, 123_456_789, "Document1 - Word");
    app.handle_ipc_event(IpcEvent::Client(ClientMsg::WindowTitleChanged {
        hwnd: 123_456_789,
        title: "Final.docx - Word".into(),
        path: Some(r"C:\Work\Final.docx".into()),
    }));
    let tab = app.model.tab(123_456_789).unwrap();
    assert_eq!(tab.title, "Final.docx");
    assert_eq!(tab.path.as_deref(), Some(r"C:\Work\Final.docx"));
}

#[test]
fn ipc_bare_app_title_removes_recycled_ghost_tab() {
    let mut app = App::new(false, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 1001, "CV_giam_gia_Dong_Da");
    add(&mut app, AppKind::Word, 1002, "SPIKE_A");
    app.model.activate(1002);

    // Word closes SPIKE_A and renames the recycled OpusApp window to bare "Word".
    app.handle_ipc_event(IpcEvent::Client(ClientMsg::WindowTitleChanged {
        hwnd: 1002,
        title: "Word".into(),
        path: None,
    }));

    assert!(app.model.tab(1002).is_none());
    let group = app.model.group(g).unwrap();
    assert_eq!(group.tabs.len(), 1);
    assert_eq!(group.active, Some(0));
    assert_eq!(group.tabs[0].hwnd, 1001);
}

#[test]
fn host_initiated_minimize_guard_suppresses_async_bounce_and_clears_on_restore() {
    let mut app = App::new(false, PersistedState::default());
    let g = GroupId(7);
    assert!(!app.is_minimize_suppressed(g));
    app.last_minimized.insert(
        g,
        MinimizeGuard {
            hwnd: 123_456_789, // non-iconic fake HWND simulates pre-SC_MINIMIZE async window
            at: Instant::now(),
            host_initiated: true,
        },
    );
    assert!(app.is_minimize_suppressed(g));
    assert!(
        !app.is_minimize_suppressed(GroupId(8)),
        "other groups unaffected"
    );
    // Clearing on restore immediately ends suppression.
    app.last_minimized.remove(&g);
    assert!(!app.is_minimize_suppressed(g));
}

#[test]
fn minimize_group_chrome_arms_guard_and_preserves_tabs_in_model() {
    let mut app = App::new(false, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 101, "A.docx - Word");
    add(&mut app, AppKind::Word, 103, "B.docx - Word");
    let doc = HWND(101 as *mut c_void);
    app.minimize_group_chrome(g, doc, true);
    let guard = app.last_minimized.get(&g).copied().unwrap();
    assert_eq!(guard.hwnd, 101);
    assert!(guard.host_initiated);
    assert!(app.is_minimize_suppressed(g));
    // on_minimized arriving shortly after host-initiated minimize must not drop or re-arm.
    app.on_minimized(doc);
    let guard_after = app.last_minimized.get(&g).copied().unwrap();
    assert_eq!(guard_after.at, guard.at);
    assert_eq!(app.model.group(g).unwrap().tabs.len(), 2);
}

#[test]
fn taskbar_owner_and_hidden_tracking_clear_on_removal_and_group_release() {
    let mut app = App::new(false, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 201, "A.docx - Word");
    add(&mut app, AppKind::Word, 203, "B.docx - Word");
    app.taskbar_owner.insert(g, 201);
    app.taskbar_hidden.insert(203);

    app.remove_dead_hwnd(201);
    assert_eq!(app.taskbar_owner.get(&g), None);
    assert!(app.taskbar_hidden.contains(&203));

    app.release_group(g);
    assert!(app.taskbar_owner.is_empty());
    assert!(app.taskbar_hidden.is_empty());
}

#[test]
fn closing_last_tab_of_a_group_drops_its_frame_entry_and_taskbar_owner() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 401, "A - Word");
    add(&mut app, AppKind::Word, 403, "B - Word");
    let g2 = app.model.split_off(403).unwrap();
    app.taskbar_owner.insert(g1, 401);
    app.taskbar_owner.insert(g2, 403);
    app.last_minimized.insert(
        g2,
        MinimizeGuard {
            hwnd: 403,
            at: Instant::now(),
            host_initiated: true,
        },
    );
    app.zfix.push((g2, 403, Instant::now()));

    app.remove_dead_hwnd(403);

    assert!(app.model.group(g2).is_none());
    assert!(!app.frames.contains_key(&g2));
    assert!(!app.taskbar_owner.contains_key(&g2));
    assert!(!app.last_minimized.contains_key(&g2));
    assert!(app.zfix.iter().all(|&(g, _, _)| g != g2));
    // The other group of the app is untouched.
    assert_eq!(app.taskbar_owner.get(&g1), Some(&401));
    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1]);
}

#[test]
fn foreground_marks_its_group_most_recent() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 501, "A - Word");
    add(&mut app, AppKind::Word, 503, "B - Word");
    let g2 = app.model.split_off(503).unwrap();
    app.model.touch(g1);
    assert_eq!(app.model.recent_group(AppKind::Word), Some(g1));

    app.handle_watch_event(WatchEvent::Foreground(HWND(503 as *mut c_void)));
    assert_eq!(app.model.recent_group(AppKind::Word), Some(g2));
    app.handle_watch_event(WatchEvent::Foreground(HWND(501 as *mut c_void)));
    assert_eq!(app.model.recent_group(AppKind::Word), Some(g1));
}

#[test]
fn a_new_tab_joins_the_group_whose_plus_was_clicked_even_if_another_is_focused_meanwhile() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 601, "A - Word");
    add(&mut app, AppKind::Word, 603, "B - Word");
    let g2 = app.model.split_off(603).unwrap();
    let t0 = Instant::now();
    app.remember_new_tab_target(AppKind::Word, g1, t0, Arc::default());
    // Word re-activates the other group's document before it shows the new one.
    app.handle_watch_event(WatchEvent::Foreground(HWND(603 as *mut c_void)));
    assert_eq!(app.model.recent_group(AppKind::Word), Some(g2));

    // Another app's window does not use it up.
    assert_eq!(app.take_new_tab_target(AppKind::Excel, t0), None);
    assert_eq!(
        app.take_new_tab_target(AppKind::Word, t0 + Duration::from_secs(2)),
        Some(g1)
    );
    // Used once: the next window goes to the recent group again.
    assert_eq!(app.take_new_tab_target(AppKind::Word, t0), None);
}

#[test]
fn a_stale_or_closed_new_tab_target_is_ignored() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 701, "A - Word");
    let t0 = Instant::now();
    app.remember_new_tab_target(AppKind::Word, g1, t0, Arc::default());
    let late = t0 + NEW_TAB_TARGET_TTL + Duration::from_secs(1);
    assert_eq!(app.take_new_tab_target(AppKind::Word, late), None);

    app.remember_new_tab_target(AppKind::Word, g1, t0, Arc::default());
    app.model.remove(701);
    assert_eq!(app.take_new_tab_target(AppKind::Word, t0), None);
}

#[test]
fn a_new_tab_request_office_turned_down_leaves_no_target_behind() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 711, "A - Word");
    add(&mut app, AppKind::Word, 713, "B - Word");
    let g2 = app.model.split_off(713).unwrap();
    let gave_up = Arc::new(AtomicBool::new(false));
    let t0 = Instant::now();
    app.remember_new_tab_target(AppKind::Word, g1, t0, Arc::clone(&gave_up));
    // Word was busy (a modal dialog): the request opened nothing.
    gave_up.store(true, Ordering::Release);
    app.model.touch(g2);
    // A document opened some other way moments later goes to the recent group.
    let soon = t0 + Duration::from_secs(3);
    assert_eq!(app.take_new_tab_target(AppKind::Word, soon), None);
    assert!(app.new_tab_target.is_none());
}

#[test]
fn reorder_message_moves_the_tab_on_the_strip() {
    let mut app = App::new(false, PersistedState::default());
    let g = add(&mut app, AppKind::Word, 301, "A.docx - Word");
    add(&mut app, AppKind::Word, 303, "B.docx - Word");
    add(&mut app, AppKind::Word, 305, "C.docx - Word");
    app.handle(g, FrameMsg::ReorderTab { from: 2, to: 0 });
    let after = app.group_hwnds(g);
    assert_eq!(after, vec![305, 301, 303]);
}

#[test]
fn tear_off_end_on_another_strip_moves_the_tab_and_drops_the_empty_group() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 601, "A - Word");
    add(&mut app, AppKind::Word, 603, "B - Word");
    add(&mut app, AppKind::Word, 605, "C - Word");
    let g2 = app.model.split_off(603).unwrap();
    app.taskbar_owner.insert(g2, 603);

    app.end_group_drag(g2, Some((g1, 1)));

    assert!(app.model.group(g2).is_none());
    assert!(!app.taskbar_owner.contains_key(&g2));
    assert_eq!(app.group_hwnds(g1), vec![601, 603, 605]);
    assert_eq!(
        app.model.group(g1).unwrap().active,
        Some(1),
        "dropped tab is active"
    );
    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1]);
    assert_eq!(app.model.recent_group(AppKind::Word), Some(g1));
}

#[test]
fn tear_off_end_off_any_strip_keeps_the_new_group() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 611, "A - Word");
    add(&mut app, AppKind::Word, 613, "B - Word");
    let g2 = app.model.split_off(613).unwrap();
    app.model.touch(g1);

    app.end_group_drag(g2, None);

    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1, g2]);
    assert_eq!(app.model.recent_group(AppKind::Word), Some(g2));
}

#[test]
fn merge_all_folds_every_other_group_of_the_app_into_this_one() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 701, "A - Word");
    add(&mut app, AppKind::Word, 703, "B - Word");
    add(&mut app, AppKind::Word, 705, "C - Word");
    let excel = add(&mut app, AppKind::Excel, 801, "E - Excel");
    let g2 = app.model.split_off(703).unwrap();
    let g3 = app.model.split_off(705).unwrap();
    app.taskbar_owner.insert(g2, 703);

    app.fold_other_groups_into(g1);

    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1]);
    assert_eq!(app.group_hwnds(g1), vec![701, 703, 705]);
    assert_eq!(
        app.model.group(g1).unwrap().active,
        Some(0),
        "active tab stays"
    );
    assert!(app.model.group(g2).is_none() && app.model.group(g3).is_none());
    assert!(!app.taskbar_owner.contains_key(&g2));
    assert_eq!(app.group_hwnds(excel), vec![801], "other apps untouched");
}

/// Excel leaves an empty grey "Excel" shell when its last workbook closes through COM.
/// A workbook already being closed (two tabs closed in quick succession) must not count
/// as one that stays open.
#[test]
fn the_last_excel_workbook_not_already_closing_quits_excel_instead_of_com() {
    let mut app = App::new(true, PersistedState::default());
    add(&mut app, AppKind::Excel, 1101, "A - Excel");
    add(&mut app, AppKind::Excel, 1103, "B - Excel");

    assert!(app.excel_close_via_com(1101), "B stays open");
    app.note_excel_closing(1101);
    assert!(
        !app.excel_close_via_com(1103),
        "A is on its way out: B is the last one"
    );
}

#[test]
fn an_excel_group_closes_whole_excel_when_the_other_group_is_already_closing() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Excel, 1101, "A - Excel");
    add(&mut app, AppKind::Excel, 1105, "C - Excel");
    app.model.split_off(1105).unwrap();

    assert!(app.group_close_uses_excel_com(g1));
    app.note_excel_closing(1105);
    assert!(!app.group_close_uses_excel_com(g1));
}

#[test]
fn closing_an_excel_group_goes_through_com_while_other_excel_groups_remain() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Excel, 1101, "A - Excel");
    add(&mut app, AppKind::Excel, 1103, "B - Excel");
    add(&mut app, AppKind::Excel, 1105, "C - Excel");
    let word = add(&mut app, AppKind::Word, 1201, "W - Word");
    let g2 = app.model.split_off(1105).unwrap();

    // A raw WM_CLOSE on a managed XLMAIN quits EXCEL.EXE, closing the other group too.
    assert!(app.group_close_uses_excel_com(g1));
    assert!(app.group_close_uses_excel_com(g2));
    assert!(!app.group_close_uses_excel_com(word));

    app.fold_other_groups_into(g1);
    assert!(
        !app.group_close_uses_excel_com(g1),
        "the app's only group may close Excel whole"
    );
}

#[test]
fn closing_the_last_tab_of_a_group_hands_focus_to_the_recent_group_of_the_app() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 1301, "A - Word");
    add(&mut app, AppKind::Word, 1303, "B - Word");
    add(&mut app, AppKind::Word, 1305, "C - Word");
    let g2 = app.model.split_off(1305).unwrap();
    app.model.touch(g2);

    app.remove_dead_hwnd(1305);

    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1]);
    // Office (or nobody) took the foreground: the app's remaining group comes forward.
    assert_eq!(
        app.group_to_front_after_close(AppKind::Word, 1303),
        Some(g1)
    );
    assert_eq!(app.group_to_front_after_close(AppKind::Word, 0), Some(g1));
    // The user is in another app: leave the foreground alone.
    assert_eq!(app.group_to_front_after_close(AppKind::Word, 0x7777), None);
}

#[test]
fn a_group_whose_source_strip_closes_mid_drag_is_finished_where_it_is() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 1401, "A - Word");
    add(&mut app, AppKind::Word, 1403, "B - Word");
    add(&mut app, AppKind::Word, 1405, "C - Word");
    let g2 = app.model.split_off(1403).unwrap();
    let g3 = app.model.split_off(1405).unwrap();
    app.model.touch(g3);
    app.group_drag = Some(GroupDrag {
        group: g2,
        source: g1,
        target: None,
    });

    // The strip holding the mouse capture goes away with its last document.
    app.remove_dead_hwnd(1401);

    assert!(app.group_drag.is_none());
    assert_eq!(
        app.model.recent_group(AppKind::Word),
        Some(g2),
        "the dragged group ends the drag in front, as if let go"
    );
}

#[test]
fn merge_all_greys_out_once_the_other_group_closes() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 1501, "A - Word");
    add(&mut app, AppKind::Word, 1503, "B - Word");
    let g2 = app.model.split_off(1503).unwrap();
    app.frames.insert(g1, Frame::create(AppKind::Word).unwrap());
    app.frames.insert(g2, Frame::create(AppKind::Word).unwrap());
    app.update_merge_flags(AppKind::Word);
    assert!(app.frames[&g1].can_merge());

    app.remove_dead_hwnd(1503);

    assert!(!app.frames[&g1].can_merge());
}

#[test]
fn a_sync_during_a_slideshow_leaves_released_powerpoint_windows_unmarked() {
    let mut app = App::new(true, PersistedState::default());
    // A real window stands in for the released presentation window.
    let doc = Frame::create(AppKind::PowerPoint).unwrap();
    let raw = doc.hwnd().0 as isize;
    let g = add(&mut app, AppKind::PowerPoint, raw, "P.pptx - PowerPoint");
    app.frames
        .insert(g, Frame::create(AppKind::PowerPoint).unwrap());
    app.ppt_slideshow_suspended = true;

    app.sync_group_inner(g, false);

    assert!(!win::window::has_managed_mark(doc.hwnd()));
}

#[test]
fn a_strip_the_cursor_left_goes_back_under_the_dragged_window() {
    let mut app = App::new(true, PersistedState::default());
    // Real windows stand in for the two groups' documents.
    let doc1 = Frame::create(AppKind::Word).unwrap();
    let doc2 = Frame::create(AppKind::Word).unwrap();
    let g1 = add(&mut app, AppKind::Word, doc1.hwnd().0 as isize, "A - Word");
    add(&mut app, AppKind::Word, doc2.hwnd().0 as isize, "B - Word");
    let g2 = app.model.split_off(doc2.hwnd().0 as isize).unwrap();
    app.frames.insert(g1, Frame::create(AppKind::Word).unwrap());
    app.frames.insert(g2, Frame::create(AppKind::Word).unwrap());
    let strip1 = app.frames[&g1].hwnd();
    // g1's strip was the drop target, raised above the dragged group's document.
    win::window::place_above(doc2.hwnd(), doc1.hwnd());
    win::window::place_above(strip1, doc2.hwnd());
    app.group_drag = Some(GroupDrag {
        group: g2,
        source: g2,
        target: Some(g1),
    });

    // The cursor moves far from any strip.
    app.tear_off_moved(-30_000, -30_000);

    assert_eq!(app.group_drag.and_then(|d| d.target), None);
    assert_eq!(
        win::window::higher_in_zorder(doc2.hwnd(), strip1),
        doc2.hwnd(),
        "the old target strip no longer floats over the dragged window"
    );
}

/// Two Word groups with real (hidden) frames: g1 = [1601] at a known place, g2 =
/// [1603, 1605].
fn two_groups_with_frames() -> (App, GroupId, GroupId) {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 1601, "A - Word");
    add(&mut app, AppKind::Word, 1603, "B - Word");
    add(&mut app, AppKind::Word, 1605, "C - Word");
    let g2 = app.model.split_off(1603).unwrap();
    app.model.move_tab(1605, g2, 1);
    app.frames.insert(g1, Frame::create(AppKind::Word).unwrap());
    app.frames.insert(g2, Frame::create(AppKind::Word).unwrap());
    // Off every monitor, so the test flashes nothing on screen, but shown: a hidden strip
    // is a minimized group's and takes no drop.
    app.frames[&g1].set_geometry(Rect {
        left: -20_000,
        top: -20_000,
        right: -19_200,
        bottom: -19_400,
    });
    app.frames[&g1].set_tabs(vec!["A".into()], Some(0));
    app.frames[&g1].show();
    // g2 is the one dragged: on top, right above g1.
    win::window::place_above(app.frames[&g2].hwnd(), app.frames[&g1].hwnd());
    (app, g1, g2)
}

fn strip_point(app: &App, gid: GroupId) -> (i32, i32) {
    let f = &app.frames[&gid];
    let r = f.rect().unwrap();
    (
        r.left + 20,
        r.top + layout::scale(STRIP_HEIGHT_DIP, f.dpi()) / 2,
    )
}

#[test]
fn letting_go_of_a_title_bar_drag_over_another_strip_merges_the_whole_group() {
    let (mut app, g1, g2) = two_groups_with_frames();
    let (x, y) = strip_point(&app, g1);
    // g1's strip is showing the drop slot for the dragged document's group.
    app.group_drag = Some(GroupDrag {
        group: g2,
        source: g2,
        target: Some(g1),
    });

    assert!(app.doc_drag_end(g2, x, y));

    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1]);
    assert_eq!(app.group_hwnds(g1), vec![1603, 1605, 1601]);
    assert!(app.group_drag.is_none());
}

#[test]
fn dragging_a_document_onto_another_strip_shows_the_drop_slot_and_merges() {
    let (mut app, g1, g2) = two_groups_with_frames();
    let (x, y) = strip_point(&app, g1);

    app.doc_drag_step(g2, x, y + 300, (800, 600));
    app.doc_drag_step(g2, x, y, (800, 600));
    assert_eq!(app.group_drag.and_then(|d| d.target), Some(g1));

    assert!(app.doc_drag_end(g2, x, y));
    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1]);
}

/// Resizing a document runs the same move/size loop: its edge reaching another strip
/// must not fold the group in.
#[test]
fn resizing_a_document_onto_another_strip_never_merges() {
    let (mut app, g1, g2) = two_groups_with_frames();
    let (x, y) = strip_point(&app, g1);

    app.doc_drag_step(g2, x, y + 300, (800, 600));
    app.doc_drag_step(g2, x, y, (800, 640));
    assert_eq!(app.group_drag.and_then(|d| d.target), None);

    assert!(!app.doc_drag_end(g2, x, y));
    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1, g2]);
}

/// A window shown by a background app lands right behind the foreground one: a group
/// torn off while another group's document is in front must still be dragged above it.
#[test]
fn a_dragged_group_rises_above_the_foreground_document_of_another_group() {
    let mut app = App::new(true, PersistedState::default());
    // Stand-ins for the two Office documents.
    let doc_a = Frame::create(AppKind::Word).unwrap();
    let doc_b = Frame::create(AppKind::Word).unwrap();
    add(&mut app, AppKind::Word, doc_a.hwnd().0 as isize, "A - Word");
    add(&mut app, AppKind::Word, doc_b.hwnd().0 as isize, "B - Word");
    let g2 = app.model.split_off(doc_b.hwnd().0 as isize).unwrap();
    app.frames.insert(g2, Frame::create(AppKind::Word).unwrap());
    let frame = app.frames[&g2].hwnd();
    win::window::place_behind(doc_b.hwnd(), frame);
    win::window::place_above(doc_a.hwnd(), frame);

    app.keep_dragged_group_above(g2, doc_a.hwnd());

    assert_eq!(
        win::window::higher_in_zorder(doc_b.hwnd(), doc_a.hwnd()),
        doc_b.hwnd()
    );
    assert_eq!(win::window::higher_in_zorder(frame, doc_a.hwnd()), frame);
}

/// The strip never takes the focus, so a tab grabbed while another app (Chrome on the other
/// monitor) is in front is torn off with that app still foreground: the dragged group must
/// still come above it, not only above other groups' documents.
#[test]
fn a_dragged_group_rises_above_another_apps_foreground_window() {
    let mut app = App::new(true, PersistedState::default());
    let doc = Frame::create(AppKind::Word).unwrap();
    add(&mut app, AppKind::Word, doc.hwnd().0 as isize, "A - Word");
    let gid = app.model.group_of(doc.hwnd().0 as isize).unwrap();
    app.frames
        .insert(gid, Frame::create(AppKind::Word).unwrap());
    let frame = app.frames[&gid].hwnd();
    // Not an Office window OffTab manages: stands in for Chrome. Shown (a foreground window
    // is), off every monitor so the test flashes nothing.
    let other_app = Frame::create(AppKind::Excel).unwrap();
    other_app.set_geometry(Rect {
        left: -21_000,
        top: -21_000,
        right: -20_200,
        bottom: -20_400,
    });
    other_app.show();
    win::window::place_behind(doc.hwnd(), frame);
    win::window::place_above(other_app.hwnd(), frame);

    app.keep_dragged_group_above(gid, other_app.hwnd());

    assert_eq!(
        win::window::higher_in_zorder(doc.hwnd(), other_app.hwnd()),
        doc.hwnd()
    );
    assert_eq!(win::window::higher_in_zorder(frame, doc.hwnd()), frame);
}

#[test]
fn a_strip_let_go_on_another_strip_merges_its_whole_group_there() {
    let (mut app, g1, g2) = two_groups_with_frames();
    let target = app.frames[&g1].hwnd();

    app.handle(g2, FrameMsg::DropGroupOn { target, slot: 1 });

    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1]);
    assert_eq!(app.group_hwnds(g1), vec![1601, 1603, 1605]);
}

#[test]
fn letting_go_of_a_title_bar_drag_elsewhere_just_moves_the_group() {
    let (mut app, g1, g2) = two_groups_with_frames();
    app.group_drag = Some(GroupDrag {
        group: g2,
        source: g2,
        target: Some(g1),
    });

    assert!(!app.doc_drag_end(g2, -30_000, -30_000));

    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1, g2]);
    assert!(app.group_drag.is_none());
}

#[test]
fn closing_a_document_mid_drag_ends_the_drag_cleanly() {
    let mut app = App::new(true, PersistedState::default());
    let g1 = add(&mut app, AppKind::Word, 901, "A - Word");
    add(&mut app, AppKind::Word, 903, "B - Word");
    let g2 = app.model.split_off(903).unwrap();
    app.group_drag = Some(GroupDrag {
        group: g2,
        source: g1,
        target: Some(g1),
    });

    // Office closes the dragged document while the mouse button is still down.
    app.remove_dead_hwnd(903);
    assert!(app.group_drag.is_none());

    // The source strip still reports the drag; nothing breaks and nothing is left over.
    app.handle(
        g1,
        FrameMsg::TearOffMoved {
            screen_x: 10,
            screen_y: 10,
        },
    );
    app.handle(
        g1,
        FrameMsg::EndTearOff {
            screen_x: 10,
            screen_y: 10,
            drop: true,
        },
    );
    assert_eq!(app.model.groups_of(AppKind::Word), vec![g1]);
    assert_eq!(app.group_hwnds(g1), vec![901]);
    assert!(app.frames.is_empty());
}

#[test]
fn a_document_moved_again_right_after_being_put_back_is_looked_at_again_later() {
    let place = Rect {
        left: 0,
        top: 68,
        right: 800,
        bottom: 600,
    };
    let t0 = Instant::now();
    assert_eq!(moved_fix(None, place, t0), MovedFix::PutBack);
    // Office moves it again 40 ms after it was put back: not now, but once the pause ends,
    // so the last move of the burst is still undone.
    let soon = t0 + Duration::from_millis(40);
    assert_eq!(
        moved_fix(Some((place, t0)), place, soon),
        MovedFix::RecheckAt(t0 + MOVED_FIX_PAUSE)
    );
    assert_eq!(
        moved_fix(Some((place, t0)), place, t0 + MOVED_FIX_PAUSE),
        MovedFix::PutBack
    );
    // Its place below the strip changed meanwhile: put it there right away.
    let other = Rect { top: 100, ..place };
    assert_eq!(moved_fix(Some((place, t0)), other, soon), MovedFix::PutBack);
}

/// Save As renames the document: the window title names the new file while the path
/// OffTab knew still names the old one, which must not keep labelling the tab.
#[test]
fn a_title_naming_another_document_wins_over_the_old_path() {
    let old = r"C:\s\OFFTAB_SANDBOX_2.docx";
    assert!(!path_names_title(
        old,
        "OFFTAB_SANDBOX_SAVEAS  -  Last saved by user - Word",
        AppKind::Word
    ));
    assert_eq!(
        clean_tab_title("OFFTAB_SANDBOX_SAVEAS - Word", Some(old), AppKind::Word),
        "OFFTAB_SANDBOX_SAVEAS"
    );
    // The same document, with or without its extension in the title: the path's name.
    assert!(path_names_title(
        old,
        "OFFTAB_SANDBOX_2 - Compatibility Mode - Word",
        AppKind::Word
    ));
    assert!(path_names_title(
        r"C:\s\Book.xlsx",
        "book.xlsx - Excel",
        AppKind::Excel
    ));
    assert_eq!(
        clean_tab_title("OFFTAB_SANDBOX_2 - Word", Some(old), AppKind::Word),
        "OFFTAB_SANDBOX_2.docx"
    );
    // No document name in the title (bare app title): keep trusting the path.
    assert!(path_names_title(old, "Word", AppKind::Word));
}

#[test]
fn pick_close_sibling_matches_the_tab_model_activates_next() {
    assert_eq!(pick_close_sibling(&[], 10), None);
    assert_eq!(pick_close_sibling(&[10], 10), None);
    assert_eq!(pick_close_sibling(&[10, 20, 30], 10), Some(20));
    assert_eq!(pick_close_sibling(&[10, 20, 30], 20), Some(30));
    assert_eq!(pick_close_sibling(&[10, 20, 30], 30), Some(20));
    assert_eq!(pick_close_sibling(&[10, 20], 99), Some(10));
}
