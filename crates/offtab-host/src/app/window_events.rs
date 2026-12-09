//! Reacting to what Office windows do on their own: focus, minimize/restore, moves, and the
//! z-order safety net that keeps a strip right behind its document.

use super::*;

impl App {
    /// Handles a `WatchEvent` delivered by `watch::install` on the UI thread.
    pub fn handle_watch_event(&mut self, ev: WatchEvent) {
        // A dragged document reports a move per mouse move: too many to trace one by one.
        if !matches!(ev, WatchEvent::Moved(_)) {
            crate::trace::log(format_args!("watch {ev:?}"));
        }
        if let WatchEvent::Foreground(hwnd) = ev {
            crate::frame::note_foreground(hwnd);
        }
        match ev {
            WatchEvent::Appeared(hwnd) => self.on_window_appeared(hwnd),
            WatchEvent::Hidden(hwnd) => self.on_window_hidden(hwnd),
            WatchEvent::Destroyed(hwnd) => self.remove_dead_hwnd(hwnd.0 as isize),
            WatchEvent::Foreground(hwnd) => self.on_foreground(hwnd),
            WatchEvent::Minimized(hwnd) => self.on_minimized(hwnd),
            WatchEvent::Restored(hwnd) => self.on_restored(hwnd),
            WatchEvent::Moved(hwnd) => self.on_moved(hwnd),
            WatchEvent::MoveSizeEnd(hwnd) => self.on_move_size_end(hwnd),
        }
    }

    pub(super) fn on_foreground(&mut self, hwnd: HWND) {
        if self.note_possible_slideshow_window(hwnd) {
            return;
        }
        self.reconcile_ppt_slideshow();

        // When our Frame becomes foreground (e.g. clicking the Word/Excel/PPT taskbar button
        // or dragging the strip), lift its active Office document immediately behind Frame
        // so both rise together above other apps (Frame is hollow below the strip!).
        // Skip when the frame already has a queued click (`SelectTab`/`CloseTab`), so we do
        // not race with `poll_frames()` activating or closing the document.
        let frame_gid = self
            .frames
            .iter()
            .find(|(_, f)| f.hwnd() == hwnd)
            .map(|(&gid, _)| gid);
        if let Some(gid) = frame_gid {
            self.model.touch(gid);
            let suppressed = self.is_minimize_suppressed(gid);
            let ppt_suspended = self.is_ppt_suspended(gid);
            let active_doc = self.active_doc(gid);
            let Some(frame) = self.frames.get(&gid) else {
                return;
            };
            if suppressed {
                frame.hide_for_minimize();
                return;
            }
            if !ppt_suspended && !win::window::is_iconic(frame.hwnd()) {
                if let Some(doc) = active_doc {
                    if win::window::is_window(doc) {
                        if win::window::is_iconic(doc) {
                            // `Frame` is a WS_EX_TOOLWINDOW (not on taskbar/Alt+Tab), so receiving
                            // foreground while `active_doc` is iconic means `active_doc` just
                            // minimized externally and Windows bounced focus to `Frame`. Hide the
                            // strip cleanly instead of un-minimizing `doc`.
                            frame.hide_for_minimize();
                            self.last_minimized.insert(
                                gid,
                                MinimizeGuard {
                                    hwnd: doc.0 as isize,
                                    at: Instant::now(),
                                    host_initiated: false,
                                },
                            );
                            return;
                        }
                        if win::window::is_foreground(hwnd) && !frame.has_pending_msgs() {
                            if !win::window::is_visible(doc) {
                                if let Some(dr) = frame.document_rect() {
                                    let wr = win::window::doc_window_rect(doc, dr);
                                    win::window::show_and_place_behind_async(doc, frame.hwnd(), wr);
                                }
                            } else {
                                win::window::place_behind_async(doc, frame.hwnd());
                            }
                        }
                    }
                }
            }
            return;
        }
        if let Some((gid, owner_hwnd)) = self.find_managed_owner(hwnd) {
            let Some(app) = self.group_app(gid) else {
                return;
            };
            if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
                return;
            }
            // Spec decision (D2): new documents go to the group the user used last.
            self.model.touch(gid);
            // Office focuses a new document the moment it shows it; it stays cloaked until
            // painted, so keep the current tab on screen instead of switching early.
            if self.reveal.iter().any(|r| r.hwnd == owner_hwnd.0 as isize) {
                return;
            }
            let frame_open = self
                .frames
                .get(&gid)
                .is_some_and(|f| !f.is_minimized_group());
            if let Some(prev) = self.active_doc(gid) {
                if frame_open && prev != owner_hwnd && win::window::is_iconic(prev) {
                    // Active tab just minimized externally (e.g. Win+Down or clicked dock icon)
                    // and Windows bounced focus to an inactive visible tab behind it. Hide the
                    // strip and inactive tabs instead of switching away from the minimized tab.
                    self.minimize_group_chrome(gid, prev, false);
                    return;
                }
            }
            if self.is_minimize_suppressed(gid) {
                // Stale focus event (either while an async SC_MINIMIZE is in flight or a
                // fallback bounce onto an inactive tab behind it). Keep the minimize intact.
                if let Some(frame) = self.frames.get(&gid) {
                    frame.hide_for_minimize();
                }
                return;
            }
            let frame_was_minimized = self
                .frames
                .get(&gid)
                .is_some_and(|f| f.restore_if_minimized(false));
            if frame_was_minimized {
                self.last_minimized.remove(&gid);
            }
            let owner_hidden =
                !win::window::is_visible(owner_hwnd) || win::window::is_iconic(owner_hwnd);
            let needs_switch = self.active_doc(gid) != Some(owner_hwnd);
            if needs_switch {
                self.model.activate(owner_hwnd.0 as isize);
            }
            self.zfix.retain(|&(g, _, _)| g != gid);
            self.zfix.push((gid, owner_hwnd.0 as isize, Instant::now()));
            if frame_was_minimized || owner_hidden || needs_switch {
                self.sync_group(gid);
                if hwnd != owner_hwnd && win::window::is_window(hwnd) {
                    win::window::set_foreground(hwnd);
                }
            } else if let Some(frame) = self.frames.get(&gid) {
                if !win::window::is_iconic(frame.hwnd()) {
                    // Lift the tab strip right behind the Office window (and behind its dialogs).
                    win::window::place_behind(frame.hwnd(), owner_hwnd);
                }
                // Re-hide any inactive tabs that were temporarily revealed (e.g., a sibling
                // shown before closing a tab, when the user clicked Cancel on "Save?").
                // Not while the foreground is a dialog of this document (the "Save?" prompt
                // itself): that sibling must stay ready underneath for when the tab goes away.
                let owner_itself = hwnd == owner_hwnd;
                let visible_inactive: Vec<isize> = self
                    .group_hwnds(gid)
                    .into_iter()
                    .filter(|&raw| {
                        let h = HWND(raw as *mut c_void);
                        owner_itself
                            && raw != owner_hwnd.0 as isize
                            && win::window::is_visible(h)
                            && !cloak::is_cloaked(h)
                    })
                    .collect();
                let doc_rect = self.frames.get(&gid).and_then(|f| f.document_rect());
                for other_raw in visible_inactive {
                    self.taskbar_hidden.remove(&other_raw);
                    Self::conceal_inactive_tab(
                        &mut self.taskbar_hidden,
                        app,
                        HWND(other_raw as *mut c_void),
                        owner_hwnd,
                        doc_rect,
                    );
                }
            }
            return;
        }

        // Foreground moved to another app (e.g. Chrome): keep every frame tucked behind its
        // own active doc so it never floats over other apps, while preserving its taskbar
        // button.
        for (&gid, frame) in &self.frames {
            if self.is_ppt_suspended(gid) || frame.is_minimized_group() {
                continue;
            }
            if let Some(doc) = self.active_doc(gid) {
                if win::window::is_window(doc) {
                    win::window::place_behind(frame.hwnd(), doc);
                }
            }
        }
    }

    pub(super) fn on_minimized(&mut self, hwnd: HWND) {
        let raw = hwnd.0 as isize;
        let Some(gid) = self.model.group_of(raw) else {
            return;
        };
        if self.active_doc(gid) != Some(hwnd) {
            return;
        }
        let already_minimizing = self.last_minimized.get(&gid).is_some_and(|g| {
            g.hwnd == raw && g.host_initiated && g.at.elapsed() < Duration::from_millis(500)
        });
        if already_minimizing {
            if let Some(frame) = self.frames.get(&gid) {
                frame.hide_for_minimize();
            }
            return;
        }
        if self.frames.contains_key(&gid) {
            self.minimize_group_chrome(gid, hwnd, false);
        }
    }

    pub(super) fn on_restored(&mut self, hwnd: HWND) {
        let raw = hwnd.0 as isize;
        let Some(gid) = self.model.group_of(raw) else {
            return;
        };
        self.last_minimized.remove(&gid);
        if let Some(frame) = self.frames.get(&gid) {
            frame.restore_if_minimized(false);
        }
        self.model.activate(raw);
        self.sync_group(gid);
    }

    pub(super) fn on_moved(&mut self, hwnd: HWND) {
        let raw = hwnd.0 as isize;
        let Some(gid) = self.model.group_of(raw) else {
            return;
        };
        if self.is_ppt_suspended(gid) || self.active_doc(gid) != Some(hwnd) {
            return;
        }
        let Some(frame) = self.frames.get(&gid) else {
            return;
        };
        if win::window::is_zoomed(hwnd) && !win::window::is_iconic(frame.hwnd()) {
            // Office's own maximize button, a double-click on its title bar or Win+Up
            // maximized the document itself (it would cover the strip): undo that and
            // maximize / restore the whole group instead, exactly like the strip's button.
            crate::trace::log(format_args!(
                "doc 0x{raw:x} maximized by Office -> group toggle"
            ));
            win::window::show_normal(hwnd);
            self.last_moved_fix.remove(&raw);
            self.handle(gid, FrameMsg::ToggleMaximize);
            return;
        }
        if frame.is_in_size_move()
            || win::window::is_iconic(frame.hwnd())
            || win::window::is_iconic(hwnd)
        {
            return;
        }
        let Some(expected) = frame.document_rect() else {
            return;
        };
        // Compare what the user sees: the window rect also spans invisible resize borders.
        let Some(actual) = win::window::visible_rect(hwnd) else {
            return;
        };
        if rects_close(actual, expected, 2) {
            return;
        }
        if self.follow_user_moved_doc(gid, hwnd, actual) {
            return;
        }
        let now = Instant::now();
        match moved_fix(self.last_moved_fix.get(&raw).copied(), expected, now) {
            MovedFix::RecheckAt(due) => {
                self.moved_recheck.insert(raw, due);
            }
            MovedFix::PutBack => {
                self.moved_recheck.remove(&raw);
                self.last_moved_fix.insert(raw, (expected, now));
                win::window::set_rect_async(hwnd, win::window::doc_window_rect(hwnd, expected));
            }
        }
    }

    /// Looks again at active documents Office kept moving right after they were put back
    /// below the strip (see `moved_recheck`), once their pause is over.
    pub fn poll_moved_recheck(&mut self) {
        if self.moved_recheck.is_empty() {
            return;
        }
        let now = Instant::now();
        let due: Vec<isize> = self
            .moved_recheck
            .iter()
            .filter(|&(_, &at)| at <= now)
            .map(|(&raw, _)| raw)
            .collect();
        for raw in due {
            self.moved_recheck.remove(&raw);
            let hwnd = HWND(raw as *mut c_void);
            if win::window::is_window(hwnd) {
                self.on_moved(hwnd);
            }
        }
    }

    /// Resolves whether `hwnd` is a managed tab or a dialog owned by one, and its group.
    pub(super) fn find_managed_owner(&self, hwnd: HWND) -> Option<(GroupId, HWND)> {
        let mut cur = hwnd;
        for _ in 0..8 {
            if let Some(gid) = self.model.group_of(cur.0 as isize) {
                return Some((gid, cur));
            }
            if let Some(owner) = win::window::owner_window(cur) {
                if owner == cur {
                    break;
                }
                cur = owner;
            } else {
                break;
            }
        }
        let root = win::window::root_owner(hwnd)?;
        self.model.group_of(root.0 as isize).map(|gid| (gid, root))
    }

    /// Safety net for z-order changes Windows sends no foreground event for (an app that is
    /// already foreground being raised again, a restore racing another app's restore): the
    /// strip of the foreground document must be the first visible window below it, or the
    /// user sees another app's strip on top of this document and clicks land there.
    pub fn check_strip_zorder(&mut self) {
        let fg = win::window::foreground();
        let Some((gid, owner)) = self.find_managed_owner(fg) else {
            return;
        };
        // Only the document itself (not its dialogs), and not while a new tab is being revealed.
        if fg != owner || self.reveal.iter().any(|r| r.hwnd == owner.0 as isize) {
            return;
        }
        let Some(frame) = self.frames.get(&gid) else {
            return;
        };
        let frame_hwnd = frame.hwnd();
        if frame.is_minimized_group()
            || win::window::is_iconic(frame_hwnd)
            || !win::window::is_visible(frame_hwnd)
            || win::window::is_iconic(owner)
        {
            return;
        }
        let group = self.group_hwnds(gid);
        let mut cur = win::window::next_in_zorder(owner);
        for _ in 0..64 {
            if cur.0.is_null() || cur == frame_hwnd {
                return;
            }
            let own_tab = group.contains(&(cur.0 as isize));
            if !own_tab && win::window::is_visible(cur) && !cloak::is_cloaked(cur) {
                break;
            }
            cur = win::window::next_in_zorder(cur);
        }
        crate::trace::log(format_args!(
            "strip {gid:?} not behind foreground {:?} (found {:?}); re-gluing",
            owner.0, cur.0
        ));
        self.on_foreground(owner);
    }

    /// Re-glues each recently focused group's strip right behind its document until Office
    /// has finished raising it (see `zfix`). `place_behind` is a no-op when already in place.
    pub fn poll_zfix(&mut self) {
        if self.zfix.is_empty() {
            return;
        }
        let now = Instant::now();
        self.zfix
            .retain(|&(_, _, at)| now.duration_since(at) < ZFIX_WINDOW);
        for &(gid, owner_raw, _) in &self.zfix {
            let owner = HWND(owner_raw as *mut c_void);
            let Some(frame) = self.frames.get(&gid) else {
                continue;
            };
            if frame.is_minimized_group()
                || win::window::is_iconic(frame.hwnd())
                || !win::window::is_window(owner)
                || !win::window::is_visible(owner)
                || win::window::is_iconic(owner)
            {
                continue;
            }
            // Only while this document still owns the foreground: never fight a switch away.
            let fg = win::window::foreground();
            if self.find_managed_owner(fg).map(|(_, o)| o) != Some(owner) {
                continue;
            }
            win::window::place_behind(frame.hwnd(), owner);
        }
    }
}
