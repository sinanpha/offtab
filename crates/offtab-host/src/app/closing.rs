//! Closing tabs and groups: asking Office to close (Excel through COM or `WM_CLOSE`), and
//! cleaning up once a window was hidden, recycled or destroyed.

use super::*;

impl App {
    pub(super) fn on_window_hidden(&mut self, hwnd: HWND) {
        let raw = hwnd.0 as isize;
        if self.ppt_slideshow_windows.remove(&raw) {
            self.reconcile_ppt_slideshow();
            return;
        }
        let Some(gid) = self.model.group_of(raw) else {
            return;
        };
        // OffTab never hides the active document unless the Frame itself is minimized.
        // If Office hides the active document (or any tab whose title became bare "Word"),
        // Office closed that document and recycled the window into its internal pool.
        let frame_open = self
            .frames
            .get(&gid)
            .is_some_and(|f| !f.is_minimized_group());
        if !frame_open {
            return;
        }
        let is_active = self.active_doc(gid) == Some(hwnd);
        let title_is_bare = win::window::is_window(hwnd)
            && filter::is_bare_app_title(&win::window::window_text(hwnd));
        if win::window::is_visible(hwnd) && !title_is_bare {
            return;
        }
        if is_active || title_is_bare {
            self.remove_recycled_hwnd(raw);
        }
    }

    pub(super) fn remove_recycled_hwnd(&mut self, raw: isize) {
        let (Some(gid), Some(app)) = (self.model.group_of(raw), self.model.app_of(raw)) else {
            return;
        };
        let Some(tab) = self.model.remove(raw) else {
            return;
        };
        let asked_to_close = self.excel_closing.remove(&raw).is_some();
        self.last_moved_fix.remove(&raw);
        self.moved_recheck.remove(&raw);
        self.clear_taskbar_tracking(raw);
        // Show the next tab FIRST: restoring the recycled window's styles and saving
        // state.json below waits on Office (busy closing), and until the next tab is up the
        // app behind shows through the hollow frame (~100ms when closing a Word tab).
        let group_left = self.model.group(gid).is_some();
        if group_left {
            self.sync_group(gid);
        }
        adopt::release_recycled(&tab, &mut self.persisted);
        if app == AppKind::Excel {
            self.close_left_excel_shell(HWND(raw as *mut c_void), asked_to_close);
        }
        self.update_watched_hwnds();
        if !group_left {
            self.persist_group_geometry(gid, app);
            self.forget_group(gid);
            self.front_after_group_closed(app);
        }
    }

    pub(super) fn remove_dead_hwnd(&mut self, raw: isize) {
        if self.ppt_slideshow_windows.remove(&raw) {
            self.reconcile_ppt_slideshow();
            return;
        }
        let (Some(gid), Some(app)) = (self.model.group_of(raw), self.model.app_of(raw)) else {
            return;
        };
        // Review Focus #1: never call set_styles on a destroyed handle.
        self.model.remove(raw);
        self.excel_closing.remove(&raw);
        self.last_moved_fix.remove(&raw);
        self.moved_recheck.remove(&raw);
        self.clear_taskbar_tracking(raw);
        self.update_watched_hwnds();
        let before = self.persisted.orphans.len();
        self.persisted.orphans.retain(|o| o.hwnd != raw);
        if self.persisted.orphans.len() != before {
            if let Err(e) = state::save(&paths::state_file(), &self.persisted) {
                eprintln!("không lưu được trạng thái sau khi gỡ cửa sổ đã đóng ({e})");
            }
        }
        if self.model.group(gid).is_none() {
            self.persist_group_geometry(gid, app);
            self.forget_group(gid);
            self.front_after_group_closed(app);
        } else {
            self.sync_group(gid);
        }
    }

    /// A group of `app` just lost its last tab: bring the app's most recently used group
    /// forward, unless the user is already in another app.
    pub(super) fn front_after_group_closed(&mut self, app: AppKind) {
        let fg = win::window::foreground().0 as isize;
        if let Some(gid) = self.group_to_front_after_close(app, fg) {
            self.sync_group(gid);
        }
    }

    /// The group of `app` to bring forward after one of its groups closed, given the
    /// foreground window then: none when that window belongs to another app.
    pub(super) fn group_to_front_after_close(
        &self,
        app: AppKind,
        foreground: isize,
    ) -> Option<GroupId> {
        let ours = foreground == 0
            || self.model.app_of(foreground) == Some(app)
            || self
                .frames
                .iter()
                .any(|(&g, f)| f.hwnd().0 as isize == foreground && self.group_app(g) == Some(app));
        if ours {
            self.model.recent_group(app)
        } else {
            None
        }
    }

    /// Closes a tab after making sure the user can see it (activating it if inactive), so a
    /// "Save changes?" prompt appears over the right document. Removal from `Model` happens
    /// later, on HIDE/NAMECHANGE/DESTROY, because the user may click Cancel.
    pub(super) fn close_tab_shown(&mut self, gid: GroupId, raw_hwnd: isize, is_inactive: bool) {
        let Some(app) = self.group_app(gid) else {
            return;
        };
        let hwnd = HWND(raw_hwnd as *mut c_void);
        let tab_hwnds = self.group_hwnds(gid);
        if is_inactive && self.model.activate(raw_hwnd) {
            // Make an inactive tab visible and foreground before closing.
            self.sync_group(gid);
        } else if win::window::is_window(hwnd) {
            // Always ensure Office owns foreground before closing so its modal
            // "Save your changes?" dialog pops up immediately without flashing.
            if win::window::is_iconic(hwnd) {
                win::window::show_restore(hwnd);
            }
            win::window::set_foreground(hwnd);
        }
        // With >= 2 tabs, reveal the tab that becomes active next behind `Frame` first, so
        // when Office hides the closing window there is no gap where the app behind shows
        // through.
        if tab_hwnds.len() >= 2 {
            if let Some(sib_raw) = pick_close_sibling(&tab_hwnds, raw_hwnd) {
                if let Some((frame_hwnd, dr)) = self
                    .frames
                    .get(&gid)
                    .and_then(|f| f.document_rect().map(|dr| (f.hwnd(), dr)))
                {
                    let sib = HWND(sib_raw as *mut c_void);
                    adopt::show_tab_behind_frame(sib, frame_hwnd, dr);
                    crate::restore::taskbar_set_tab(sib, false);
                    self.taskbar_hidden.remove(&sib_raw);
                    // Keep the closing tab frontmost so any "Save changes?" modal
                    // appears over it rather than behind the revealed sibling.
                    if win::window::is_window(hwnd) {
                        win::window::set_foreground(hwnd);
                    }
                }
            }
        }
        // While Excel has another workbook window open (in any group; Excel 365 then
        // destroys the closed `XLMAIN` cleanly with no grey shell or bare "Excel" title),
        // close ONLY this workbook / Protected View window via COM: a raw `WM_CLOSE` on an
        // OffTab-managed `XLMAIN` quits the entire `EXCEL.EXE`.
        if app == AppKind::Excel {
            let via_com = self.excel_close_via_com(raw_hwnd);
            self.close_excel_window(hwnd, via_com);
        } else {
            adopt::request_close(hwnd);
        }
    }

    /// Result of a background `Saved` check for an inactive tab the user asked to close.
    pub(super) fn on_saved_state(
        &mut self,
        app: AppKind,
        raw_hwnd: isize,
        saved: office_com::SavedState,
    ) {
        let hwnd = HWND(raw_hwnd as *mut c_void);
        let Some(gid) = self.model.group_of(raw_hwnd) else {
            return;
        };
        if !win::window::is_window(hwnd) {
            return;
        }
        let still_inactive = self.active_doc(gid).is_some_and(|h| h != hwnd);
        if saved == office_com::SavedState::Saved && still_inactive {
            // Nothing to save: close it where it is; the current tab stays on screen.
            if app == AppKind::Excel {
                let via_com = self.excel_close_via_com(raw_hwnd);
                self.close_excel_window(hwnd, via_com);
            } else {
                adopt::request_close(hwnd);
            }
            return;
        }
        self.close_tab_shown(gid, raw_hwnd, still_inactive);
    }

    /// Windows of `app`'s tabs in every group, so COM calls reach the instances that own them.
    /// Closing group `gid` whole must close its Excel workbooks one by one via COM: another
    /// Excel group is open, and a raw `WM_CLOSE` on a managed `XLMAIN` quits all of Excel.
    pub(super) fn group_close_uses_excel_com(&self, gid: GroupId) -> bool {
        self.group_app(gid) == Some(AppKind::Excel)
            && self.excel_staying_open(&self.group_hwnds(gid)) > 0
    }

    /// Whether closing Excel window `raw` must go through COM (another workbook stays open:
    /// a raw `WM_CLOSE` on a managed `XLMAIN` would quit `EXCEL.EXE` with it) rather than
    /// `WM_CLOSE` (it is the last one: COM would leave an empty grey "Excel" shell).
    pub(super) fn excel_close_via_com(&self, raw: isize) -> bool {
        self.excel_staying_open(&[raw]) > 0
    }

    /// Excel workbook windows outside `closing` that are not already on their way out.
    pub(super) fn excel_staying_open(&self, closing: &[isize]) -> usize {
        let now = Instant::now();
        self.com_hints(AppKind::Excel)
            .into_iter()
            .filter(|h| !closing.contains(h))
            .filter(|h| {
                !self
                    .excel_closing
                    .get(h)
                    .is_some_and(|&at| now.duration_since(at) < EXCEL_CLOSE_PENDING)
            })
            .count()
    }

    pub(super) fn note_excel_closing(&mut self, raw: isize) {
        let now = Instant::now();
        self.excel_closing
            .retain(|_, at| now.duration_since(*at) < EXCEL_CLOSE_PENDING);
        self.excel_closing.insert(raw, now);
    }

    /// Asks Excel to close workbook window `hwnd`, through COM when `via_com`.
    pub(super) fn close_excel_window(&mut self, hwnd: HWND, via_com: bool) {
        self.note_excel_closing(hwnd.0 as isize);
        if via_com {
            let raw_title = win::window::window_text(hwnd);
            self.excel_closer.close_tab(hwnd, raw_title);
        } else {
            adopt::request_close(hwnd);
        }
    }

    /// An Excel window OffTab closed turned into the empty "Excel" shell (its last workbook
    /// went through COM after all): close the shell too, quitting that empty Excel, unless the
    /// process still shows another document.
    pub(super) fn close_left_excel_shell(&self, hwnd: HWND, asked_to_close: bool) {
        if !asked_to_close || !win::window::is_window(hwnd) {
            return;
        }
        let pid = win::window::window_pid(hwnd);
        let others = win::discover::office_windows()
            .map(|ws| {
                ws.iter()
                    .filter(|(h, app, title)| {
                        *h != hwnd
                            && *app == AppKind::Excel
                            && win::window::window_pid(*h) == pid
                            && win::window::is_visible(*h)
                            && !filter::is_bare_app_title(title)
                    })
                    .count()
            })
            // Could not look: never risk quitting Excel with something open.
            .unwrap_or(1);
        if filter::should_close_bare_excel_shell(
            asked_to_close,
            win::window::is_visible(hwnd),
            others,
        ) {
            crate::trace::log(format_args!(
                "empty Excel shell {:?} left after closing its workbook: closing it",
                hwnd.0
            ));
            win::window::post_close(hwnd);
        }
    }

    /// Removes tabs whose Office `HWND` is no longer a valid window, clears their orphan
    /// records from `state.json`, and drops the frame of any group that became empty.
    pub fn prune_closed_tabs(&mut self) {
        self.reconcile_ppt_slideshow();
        let mut orphans_changed = false;
        let mut modified: Vec<(GroupId, AppKind)> = Vec::new();

        for gid in self.model.group_ids() {
            let (dead, recycled): (Vec<isize>, Vec<isize>) = self
                .model
                .group(gid)
                .map(|g| {
                    let mut dead = Vec::new();
                    let mut recycled = Vec::new();
                    for t in &g.tabs {
                        let h = HWND(t.hwnd as *mut c_void);
                        if !win::window::is_window(h) {
                            dead.push(t.hwnd);
                        } else if filter::is_bare_app_title(&win::window::window_text(h)) {
                            recycled.push(t.hwnd);
                        }
                    }
                    (dead, recycled)
                })
                .unwrap_or_default();
            if dead.is_empty() && recycled.is_empty() {
                continue;
            }
            let Some(app) = self.group_app(gid) else {
                continue;
            };
            for hwnd in dead {
                self.model.remove(hwnd);
                self.last_moved_fix.remove(&hwnd);
                self.moved_recheck.remove(&hwnd);
                self.clear_taskbar_tracking(hwnd);
                let before = self.persisted.orphans.len();
                self.persisted.orphans.retain(|o| o.hwnd != hwnd);
                if self.persisted.orphans.len() != before {
                    orphans_changed = true;
                }
            }
            for hwnd in recycled {
                if let Some(tab) = self.model.remove(hwnd) {
                    self.last_moved_fix.remove(&hwnd);
                    self.moved_recheck.remove(&hwnd);
                    self.clear_taskbar_tracking(hwnd);
                    adopt::release_recycled(&tab, &mut self.persisted);
                }
            }
            modified.push((gid, app));
        }

        if !modified.is_empty() {
            self.update_watched_hwnds();
        }

        // Also clear any lingering orphan records whose window handles are no longer valid
        // and no longer tracked in `self.model`.
        let before_orphans = self.persisted.orphans.len();
        self.persisted.orphans.retain(|o| {
            self.model.app_of(o.hwnd).is_some()
                || win::window::is_window(HWND(o.hwnd as *mut c_void))
        });
        if self.persisted.orphans.len() != before_orphans {
            orphans_changed = true;
        }

        if orphans_changed {
            if let Err(e) = state::save(&paths::state_file(), &self.persisted) {
                eprintln!("không lưu được trạng thái sau khi dọn tab đã đóng ({e})");
            }
        }

        for (gid, app) in modified {
            if self.model.group(gid).is_some() {
                self.sync_group(gid);
                continue;
            }
            // Its last tab went: like a close seen through Office's own events, remember where
            // the group was and bring the app's next group forward.
            self.persist_group_geometry(gid, app);
            self.forget_group(gid);
            self.front_after_group_closed(app);
        }
    }

    /// Releases every adopted Office window of the group and destroys its frame.
    pub fn release_group(&mut self, gid: GroupId) {
        let Some(app) = self.group_app(gid) else {
            self.forget_group(gid);
            return;
        };
        self.persist_group_geometry(gid, app);
        let already_released_for_slideshow =
            app == AppKind::PowerPoint && self.ppt_slideshow_suspended;
        for hwnd in self.group_hwnds(gid) {
            if let Some(tab) = self.model.remove(hwnd) {
                self.last_moved_fix.remove(&hwnd);
                self.moved_recheck.remove(&hwnd);
                self.clear_taskbar_tracking(hwnd);
                if !already_released_for_slideshow {
                    adopt::release(&tab, &mut self.persisted);
                }
            }
        }
        self.forget_group(gid);
        if already_released_for_slideshow && self.model.groups_of(AppKind::PowerPoint).is_empty() {
            self.ppt_slideshow_suspended = false;
            self.ppt_suspended_hwnds.clear();
            self.ppt_suspended_active.clear();
            self.ppt_slideshow_windows.clear();
        }
        self.update_watched_hwnds();
    }

    /// Releases every adopted Office window across all apps.
    pub fn release_all(&mut self) {
        for gid in self.model.group_ids() {
            self.release_group(gid);
        }
    }
}
