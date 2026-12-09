//! Moving tabs and groups: tearing a tab off, dragging a group by its document or its strip,
//! dropping onto another strip, and merging groups.

use super::*;

impl App {
    /// The user (by the document's own title bar or edges) or Windows Snap moved the active
    /// document to `actual` (its visible bounds): move the group with it instead of snapping it
    /// back. Returns `false` when this is neither, so the caller puts the document back below
    /// the strip.
    pub(super) fn follow_user_moved_doc(&mut self, gid: GroupId, hwnd: HWND, actual: Rect) -> bool {
        let raw = hwnd.0 as isize;
        let arranged = win::window::is_arranged(hwnd);
        let in_loop = win::window::is_in_move_size(hwnd);
        if in_loop && self.doc_dragging != Some(raw) {
            self.doc_dragging = Some(raw);
            self.doc_drag_size = None;
            self.doc_drag_resized = false;
        }
        let Some(frame) = self.frames.get(&gid) else {
            return false;
        };
        if in_loop || (self.doc_dragging == Some(raw) && !arranged) {
            // Dragging or resizing the document: the strip rides right above it. Even a
            // snapped document resized along its shared edge stays put, strip included.
            frame.move_group_to(frame.group_rect_around_document(actual), true);
            if in_loop {
                if let Some((x, y)) = win::window::cursor_pos() {
                    self.doc_drag_step(gid, x, y, (actual.width(), actual.height()));
                }
            }
            return true;
        }
        if arranged {
            // Snapped into a zone: the whole group fills that zone, document below the strip.
            // The window rect includes invisible resize borders; the zone is the visible bounds.
            // Guard against Windows re-asserting the zone over and over.
            let zone = win::window::extended_frame_bounds(hwnd).unwrap_or(actual);
            let now = Instant::now();
            if self.last_zone_fill.is_some_and(|(h, z, at)| {
                h == raw && z == zone && now.duration_since(at) < Duration::from_millis(1000)
            }) {
                return false;
            }
            crate::trace::log(format_args!(
                "doc 0x{raw:x} snapped -> group fills {zone:?}"
            ));
            self.last_zone_fill = Some((raw, zone, now));
            frame.move_group_to(zone, false);
            return true;
        }
        false
    }

    pub(super) fn on_move_size_end(&mut self, hwnd: HWND) {
        let raw = hwnd.0 as isize;
        let Some(gid) = self.model.group_of(raw) else {
            return;
        };
        if self.is_ppt_suspended(gid) || self.doc_dragging != Some(raw) {
            return;
        }
        // The user let go of the document: over another strip of the app the whole group
        // joins it; otherwise settle the group on its final rect (or on the Snap zone it was
        // dropped into) and re-fit the cloaked tabs.
        self.doc_dragging = None;
        if let Some((x, y)) = win::window::cursor_pos() {
            if self.doc_drag_end(gid, x, y) {
                return;
            }
        }
        if let (Some(frame), Some(actual)) =
            (self.frames.get(&gid), win::window::visible_rect(hwnd))
        {
            if !win::window::is_iconic(hwnd) && !win::window::is_zoomed(hwnd) {
                if win::window::is_arranged(hwnd) {
                    let zone = win::window::extended_frame_bounds(hwnd).unwrap_or(actual);
                    self.last_zone_fill = Some((raw, zone, Instant::now()));
                    frame.move_group_to(zone, false);
                } else {
                    frame.move_group_to(frame.group_rect_around_document(actual), false);
                }
            }
        }
    }

    /// Group `gid`'s document is in its move/size loop, `size` big, the cursor at `(x, y)`.
    /// Dragged by its own title bar, another strip of the app under the cursor shows where the
    /// whole group would land.
    pub(super) fn doc_drag_step(&mut self, gid: GroupId, x: i32, y: i32, size: (i32, i32)) {
        if self.group_drag.is_some_and(|d| d.group != gid) {
            // A tab is being dragged off some strip.
            return;
        }
        match self.doc_drag_size {
            None => self.doc_drag_size = Some(size),
            Some(start) if start != size => self.doc_drag_resized = true,
            Some(_) => {}
        }
        if self.doc_drag_resized {
            self.clear_doc_drag(gid);
            return;
        }
        let target = self.group_drag.and_then(|d| d.target);
        self.group_drag = Some(GroupDrag {
            group: gid,
            source: gid,
            target,
        });
        self.tear_off_moved(x, y);
    }

    /// The title-bar drag of group `gid`'s document ended with the cursor at `(x, y)`. Over a
    /// strip showing a drop slot, every tab of the group moves there (returns `true`).
    pub(super) fn doc_drag_end(&mut self, gid: GroupId, x: i32, y: i32) -> bool {
        self.doc_drag_size = None;
        if std::mem::take(&mut self.doc_drag_resized) {
            self.clear_doc_drag(gid);
            return false;
        }
        if !self
            .group_drag
            .is_some_and(|d| d.group == gid && d.source == gid)
        {
            return false;
        }
        // Settle the target at the final point (a strip the cursor just left goes back down).
        self.tear_off_moved(x, y);
        let drag = self.group_drag.take();
        for frame in self.frames.values() {
            frame.set_drop_indicator(None);
        }
        let target = drag
            .and_then(|d| d.target)
            .and_then(|tg| self.drop_target_at(gid, x, y, Some(tg)));
        crate::trace::log(format_args!(
            "title-bar drag of {gid:?} ended at ({x}, {y}): drop on {target:?}"
        ));
        match target {
            Some(t) => {
                self.end_group_drag(gid, Some(t));
                true
            }
            None => false,
        }
    }

    /// Ends group `gid`'s title-bar drag with no drop: a strip showing the slot goes back down.
    pub(super) fn clear_doc_drag(&mut self, gid: GroupId) {
        let Some(drag) = self
            .group_drag
            .filter(|d| d.group == gid && d.source == gid)
        else {
            return;
        };
        self.group_drag = None;
        if let Some(tg) = drag.target {
            if let Some(f) = self.frames.get(&tg) {
                f.set_drop_indicator(None);
                if let Some(doc) = self.active_doc(tg) {
                    win::window::place_behind(f.hwnd(), doc);
                }
            }
        }
    }

    /// "Tách ra": the tab moves into a new group whose window opens 32 DIP below and to the
    /// right of this one, not maximized. A lone tab stays where it is.
    pub(super) fn detach_tab(&mut self, gid: GroupId, index: usize) {
        let Some(raw) = self.tab_at(gid, index).map(|t| t.hwnd) else {
            return;
        };
        let Some(frame) = self.frames.get(&gid) else {
            return;
        };
        let off = layout::scale(32, frame.dpi());
        let r = win::window::get_restore_rect(frame.hwnd());
        let rect = Rect {
            left: r.left + off,
            top: r.top + off,
            right: r.right + off,
            bottom: r.bottom + off,
        };
        let Some(new_gid) = self.model.split_off(raw) else {
            return;
        };
        if self.place_new_group(gid, new_gid, raw, index, rect, true) {
            self.model.touch(new_gid);
        }
    }

    /// Gives group `new`, just split off `source` with tab `raw` (at `index` there), its own
    /// floating frame at `rect`, then refreshes both groups. When no frame can be made the tab
    /// goes back to `index`.
    pub(super) fn place_new_group(
        &mut self,
        source: GroupId,
        new: GroupId,
        raw: isize,
        index: usize,
        rect: Rect,
        take_foreground: bool,
    ) -> bool {
        let monitors = win::discover::display_monitors();
        let seed = HWND(raw as *mut c_void);
        if self
            .ensure_frame(new, seed, &monitors, FramePlacement::Floating(rect))
            .is_err()
        {
            // The tab goes back where it was.
            self.model.move_tab(raw, source, index);
            self.sync_group_inner(source, false);
            return false;
        }
        self.update_watched_hwnds();
        self.sync_group_inner(source, false);
        self.sync_group_inner(new, take_foreground);
        true
    }

    /// A tab was pulled off group `gid`'s strip at screen point `(x, y)`: it becomes a group
    /// of its own whose window follows the cursor. A lone tab takes its own group's window
    /// along instead (a maximized one first comes off at a floating size, like Chrome).
    pub(super) fn begin_tear_off(&mut self, gid: GroupId, index: usize, x: i32, y: i32) {
        let Some(tab) = self.tab_at(gid, index).cloned() else {
            return;
        };
        let lone = self.group_hwnds(gid).len() == 1;
        let Some(source) = self.frames.get(&gid) else {
            return;
        };
        let source_hwnd = source.hwnd();
        let dpi = source.dpi();
        let maximized = source.is_maximized();
        let monitor = monitor_for_point(&win::discover::display_monitors(), x, y);
        let dragged = if lone {
            if maximized {
                let restore = win::window::get_restore_rect(source_hwnd);
                let (doc, _, _) = layout::detached_window_rect(x, y, restore, monitor, dpi);
                source.move_group_to(source.group_rect_around_document(doc), false);
            }
            gid
        } else {
            let (doc, _, _) = layout::detached_window_rect(x, y, tab.original_rect, monitor, dpi);
            let rect = source.group_rect_around_document(doc);
            let Some(new_gid) = self.model.split_off(tab.hwnd) else {
                return;
            };
            if !self.place_new_group(gid, new_gid, tab.hwnd, index, rect, false) {
                return;
            }
            new_gid
        };
        let grab = self.frames.get(&dragged).and_then(|f| {
            if lone && !maximized {
                grab_where_it_is(f, x, y)
            } else {
                grab_at_first_tab(f, x, y)
            }
        });
        let dragged_hwnd = self.frames.get(&dragged).map(Frame::hwnd);
        let attached = match (grab, dragged_hwnd, self.frames.get(&gid)) {
            (Some((gx, gy)), Some(to), Some(src)) => src.attach_tear_off_drag(to, gx, gy),
            _ => false,
        };
        crate::trace::log(format_args!(
            "tear off {gid:?} tab {index} -> {dragged:?} following cursor: {attached}"
        ));
        if attached {
            self.group_drag = Some(GroupDrag {
                group: dragged,
                source: gid,
                target: None,
            });
            self.keep_dragged_group_above(dragged, win::window::foreground());
        } else {
            // The button was already up: the new group simply stays where it opened.
            self.end_group_drag(dragged, None);
        }
    }

    /// The dragged group stays in front of `fg`, the foreground window: Windows puts a window
    /// shown by a background app (the new group's) right behind the foreground one, so the
    /// group being dragged would slide under it. The strip never takes the focus, so `fg` is
    /// another group's document or just as well another app (Chrome on the other monitor).
    pub(super) fn keep_dragged_group_above(&self, dragged: GroupId, fg: HWND) {
        let (owner_gid, owner) = match self.find_managed_owner(fg) {
            Some(found) => (Some(found.0), found.1),
            None => {
                let root = win::window::root_owner(fg).unwrap_or(fg);
                // Never right above an always-on-top window: that would pin the group on top.
                if root.0.is_null()
                    || !win::window::is_visible(root)
                    || win::window::is_topmost(root)
                {
                    return;
                }
                (None, root)
            }
        };
        let (Some(frame), Some(doc)) = (
            self.frames.get(&dragged).map(Frame::hwnd),
            self.active_doc(dragged),
        ) else {
            return;
        };
        if owner_gid == Some(dragged)
            || owner == frame
            || owner == doc
            || win::window::higher_in_zorder(doc, owner) == doc
        {
            return;
        }
        win::window::place_above(doc, owner);
        win::window::place_above(frame, doc);
    }

    /// The dragged group's window follows the cursor (moved by the capturing strip); show
    /// where it would land on another strip of the same app.
    pub(super) fn tear_off_moved(&mut self, x: i32, y: i32) {
        let Some(drag) = self.group_drag else {
            return;
        };
        if drag.source != drag.group {
            self.keep_dragged_group_above(drag.group, win::window::foreground());
        }
        let target = self.drop_target_at(drag.group, x, y, drag.target);
        let target_gid = target.map(|(g, _)| g);
        if drag.target != target_gid {
            if let Some(old_gid) = drag.target {
                if let Some(old) = self.frames.get(&old_gid) {
                    old.set_drop_indicator(None);
                    // The strip was raised over the dragged window: it goes back right below
                    // its own document, under the dragged window again.
                    if let Some(doc) = self.active_doc(old_gid) {
                        win::window::place_behind(old.hwnd(), doc);
                    }
                }
            }
        }
        if let Some((tg, slot)) = target {
            // The target strip goes above the dragged group's frame and document, whichever is
            // higher (a new group's frame starts above its document), so the drop slot shows
            // (like Chrome).
            let dragged_frame = self.frames.get(&drag.group).map(Frame::hwnd);
            let dragged_top = match (dragged_frame, self.active_doc(drag.group)) {
                (Some(f), Some(doc)) => Some(win::window::higher_in_zorder(f, doc)),
                (f, doc) => f.or(doc),
            };
            if let (Some(f), Some(dragged_top)) = (self.frames.get(&tg), dragged_top) {
                f.set_drop_indicator(Some(slot));
                if drag.target != Some(tg) {
                    win::window::place_above(f.hwnd(), dragged_top);
                }
            }
        }
        self.group_drag = Some(GroupDrag {
            target: target_gid,
            ..drag
        });
    }

    pub(super) fn end_tear_off(&mut self, x: i32, y: i32, drop: bool) {
        let Some(drag) = self.group_drag.take() else {
            return;
        };
        let target = if drop {
            self.drop_target_at(drag.group, x, y, drag.target)
        } else {
            None
        };
        for frame in self.frames.values() {
            frame.set_drop_indicator(None);
        }
        self.end_group_drag(drag.group, target);
    }

    /// Finishes dragging group `dragged`. Dropped on a strip (`target`: group, slot), its tabs
    /// move there and the emptied group goes away; otherwise it stays where it was let go, even
    /// past a screen edge, moved only if its strip would be out of reach. Either way the
    /// receiving group comes to the front.
    pub(super) fn end_group_drag(&mut self, dragged: GroupId, target: Option<(GroupId, usize)>) {
        if self.model.group(dragged).is_none() {
            // Its document closed meanwhile.
            self.forget_group(dragged);
            return;
        }
        let target = target.filter(|&(tg, _)| tg != dragged && self.model.group(tg).is_some());
        if let Some((tg, slot)) = target {
            let active = self.active_doc(dragged).map(|h| h.0 as isize);
            for (i, raw) in self.group_hwnds(dragged).into_iter().enumerate() {
                self.model.move_tab(raw, tg, slot + i);
            }
            if let Some(raw) = active {
                self.model.activate(raw);
            }
            if self.model.group(dragged).is_none() {
                self.forget_group(dragged);
            }
            self.model.touch(tg);
            self.update_watched_hwnds();
            self.sync_group(tg);
            return;
        }
        if let Some(frame) = self.frames.get(&dragged) {
            if let Some(r) = win::window::get_rect(frame.hwnd()) {
                let monitors = win::discover::display_monitors();
                let fitted = layout::keep_strip_reachable(r, &monitors, frame.dpi());
                if fitted != r {
                    frame.move_group_to(fitted, false);
                }
            }
        }
        self.model.touch(dragged);
        self.sync_group(dragged);
    }

    /// The strip of another group of the dragged group's app under screen point `(x, y)`,
    /// with the insertion slot there. A new candidate must be visible at that point (not
    /// behind another app); the `current` target, raised above the dragged window, stays.
    pub(super) fn drop_target_at(
        &self,
        dragged: GroupId,
        x: i32,
        y: i32,
        current: Option<GroupId>,
    ) -> Option<(GroupId, usize)> {
        let app = self.group_app(dragged)?;
        let dragged_frame = self.frames.get(&dragged)?;
        let dragged_hwnd = dragged_frame.hwnd();
        let candidates: Vec<GroupId> = self
            .model
            .groups_of(app)
            .into_iter()
            .filter(|&g| g != dragged)
            .collect();
        if candidates.is_empty() {
            // The usual case while a lone group's document is dragged: skip the z-order walk.
            return None;
        }
        let strips: Vec<(GroupId, Rect, usize, i32)> = self
            .frames_in_zorder(dragged_hwnd, candidates)
            .into_iter()
            .filter_map(|g| {
                let f = self.frames.get(&g)?;
                if f.is_minimized_group() {
                    return None;
                }
                let (count, scroll_x) = f.strip_metrics();
                Some((g, f.rect()?, count, scroll_x))
            })
            .collect();
        let (tg, slot) = layout::drop_target(&strips, dragged, x, y, dragged_frame.dpi())?;
        if current == Some(tg) {
            return Some((tg, slot));
        }
        let f = self.frames.get(&tg)?;
        win::window::is_drop_target_visible_under(dragged_hwnd, f.hwnd(), self.active_doc(tg), x, y)
            .then_some((tg, slot))
    }

    /// `gids` ordered by how near their frames are below window `from` in z-order. Frames
    /// not found below it (above it, like a raised drop target) come first.
    pub(super) fn frames_in_zorder(&self, from: HWND, gids: Vec<GroupId>) -> Vec<GroupId> {
        let mut ranked: Vec<(usize, GroupId)> = gids.into_iter().map(|g| (0, g)).collect();
        let mut cur = from;
        for depth in 1..=1024 {
            cur = win::window::next_in_zorder(cur);
            if cur.0.is_null() {
                break;
            }
            if let Some(entry) = ranked
                .iter_mut()
                .find(|(_, g)| self.frames.get(g).is_some_and(|f| f.hwnd() == cur))
            {
                entry.0 = depth;
            }
        }
        ranked.sort_by_key(|&(depth, _)| depth);
        ranked.into_iter().map(|(_, g)| g).collect()
    }

    /// "Gộp tất cả cửa sổ vào đây": every other group of the app folds into this one, and any
    /// document window of the app no group knows yet is offered for adoption. The tab that
    /// was active stays active.
    pub(super) fn merge_all(&mut self, gid: GroupId) {
        let Some(app) = self.group_app(gid) else {
            return;
        };
        let was_active = self.active_doc(gid).map(|h| h.0 as isize);
        self.fold_other_groups_into(gid);
        // Stray windows join the most recently used group: this one.
        self.model.touch(gid);
        if let Ok(windows) = win::discover::office_windows() {
            for (hwnd, kind, _) in windows {
                if kind == app && self.model.app_of(hwnd.0 as isize).is_none() {
                    self.on_window_appeared(hwnd);
                }
            }
        }
        if let Some(raw) = was_active.filter(|&h| self.model.tab(h).is_some()) {
            self.model.activate(raw);
        }
        self.update_watched_hwnds();
        self.sync_group(gid);
    }

    /// Every other group of the app moves its tabs to the end of group `gid` and goes away;
    /// the tab active in `gid` stays active.
    pub(super) fn fold_other_groups_into(&mut self, gid: GroupId) {
        let Some(app) = self.group_app(gid) else {
            return;
        };
        let was_active = self.active_doc(gid).map(|h| h.0 as isize);
        for other in self.model.groups_of(app) {
            if other != gid && self.model.merge_group(other, gid) {
                self.forget_group(other);
            }
        }
        if let Some(raw) = was_active {
            self.model.activate(raw);
        }
    }
}
