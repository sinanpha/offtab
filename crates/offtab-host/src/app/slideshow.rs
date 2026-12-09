//! PowerPoint slide shows: release PowerPoint windows and hide its strips while a show runs.

use super::*;

impl App {
    pub(super) fn note_possible_slideshow_window(&mut self, hwnd: HWND) -> bool {
        if win::window::window_class(hwnd)
            .as_deref()
            .is_some_and(is_ppt_slideshow_class)
            && win::window::is_visible(hwnd)
        {
            self.ppt_slideshow_windows.insert(hwnd.0 as isize);
            self.suspend_powerpoint_for_slideshow();
            return true;
        }
        false
    }

    pub(super) fn reconcile_ppt_slideshow(&mut self) {
        self.ppt_slideshow_windows.retain(|&raw| {
            let h = HWND(raw as *mut c_void);
            win::window::is_window(h) && win::window::is_visible(h)
        });
        if self.ppt_slideshow_windows.is_empty() && self.ppt_slideshow_suspended {
            self.resume_powerpoint_after_slideshow();
        }
    }

    /// Spec §9 / Task 13 Step 3: temporarily releases PowerPoint windows and hides every
    /// PowerPoint tab strip during full-screen slide show, leaving Word and Excel untouched.
    pub(crate) fn suspend_powerpoint_for_slideshow(&mut self) {
        if self.ppt_slideshow_suspended {
            return;
        }
        let groups = self.model.groups_of(AppKind::PowerPoint);
        let tabs: Vec<Tab> = groups
            .iter()
            .filter_map(|&gid| self.model.group(gid))
            .flat_map(|g| g.tabs.iter().cloned())
            .collect();
        if tabs.is_empty() {
            return;
        }

        self.ppt_slideshow_suspended = true;
        self.ppt_suspended_hwnds = tabs.iter().map(|t| t.hwnd).collect();
        self.ppt_suspended_active = groups
            .iter()
            .filter_map(|&gid| self.active_doc(gid))
            .map(|h| h.0 as isize)
            .collect();

        for &gid in &groups {
            if let Some(frame) = self.frames.get(&gid) {
                frame.set_active_doc(None);
                frame.hide();
            }
            self.taskbar_owner.remove(&gid);
        }
        for tab in &tabs {
            self.clear_taskbar_tracking(tab.hwnd);
            adopt::release(tab, &mut self.persisted);
        }
    }

    /// Re-adopts previously suspended PowerPoint windows and restores every PowerPoint tab
    /// strip once full-screen slide show exits.
    pub(crate) fn resume_powerpoint_after_slideshow(&mut self) {
        if !self.ppt_slideshow_suspended {
            return;
        }
        self.ppt_slideshow_suspended = false;
        let suspended = std::mem::take(&mut self.ppt_suspended_hwnds);
        let prev_active = std::mem::take(&mut self.ppt_suspended_active);

        // Groups whose documents all went away during the show lose their frame.
        let model = &self.model;
        let gone: Vec<GroupId> = self
            .frames
            .keys()
            .copied()
            .filter(|&gid| model.group(gid).is_none())
            .collect();
        for gid in gone {
            self.forget_group(gid);
        }

        let monitors = win::discover::display_monitors();
        let mut shown = Vec::new();
        for gid in self.model.groups_of(AppKind::PowerPoint) {
            let live: Vec<HWND> = suspended
                .iter()
                .copied()
                .filter(|&raw| self.model.group_of(raw) == Some(gid))
                .map(|raw| HWND(raw as *mut c_void))
                .filter(|&h| win::window::is_window(h))
                .collect();
            if live.is_empty() {
                continue;
            }
            if self
                .ensure_frame(gid, live[0], &monitors, FramePlacement::Remembered)
                .is_err()
            {
                continue;
            }
            let Some(doc_rect) = self.frames.get(&gid).and_then(|f| f.document_rect()) else {
                continue;
            };
            for (idx, hwnd) in live.into_iter().enumerate() {
                let raw = hwnd.0 as isize;
                let register_tb = idx == 0 && !self.taskbar_owner.contains_key(&gid);
                if let Ok(fresh) = adopt::adopt(
                    hwnd,
                    AppKind::PowerPoint,
                    doc_rect,
                    register_tb,
                    &mut self.persisted,
                ) {
                    self.clear_taskbar_tracking(raw);
                    if let Some(tab) = self.model.tab_mut(raw) {
                        tab.title =
                            clean_tab_title(&fresh.title, tab.path.as_deref(), AppKind::PowerPoint);
                        tab.original = fresh.original;
                        tab.original_rect = fresh.original_rect;
                    }
                }
            }
            for &raw in &prev_active {
                if self.model.group_of(raw) == Some(gid) {
                    self.model.activate(raw);
                }
            }
            if let Some(frame) = self.frames.get(&gid) {
                frame.show();
            }
            self.sync_group_inner(gid, false);
            shown.push(gid);
        }
        // Only the group the user last worked in comes back to the front, not the newest.
        if let Some(gid) = self
            .model
            .recent_group(AppKind::PowerPoint)
            .filter(|g| shown.contains(g))
        {
            self.sync_group(gid);
        }
    }
}
