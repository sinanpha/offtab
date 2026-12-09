//! Taking Office windows into groups: discovery at start, new windows, parked bare-title
//! windows, the `+` target, revealing a new tab behind a cloak, and path/title resolution.

use super::*;

impl App {
    /// Scans already-open Office windows at host startup, adopts every eligible one,
    /// and creates one `Frame` per app that has at least one adopted tab.
    pub fn adopt_existing(&mut self) -> windows::core::Result<usize> {
        let candidates = win::discover::office_windows()?;
        let monitors = win::discover::display_monitors();
        let sandbox_dir = paths::sandbox_dir().to_string_lossy().into_owned();
        let sandbox_files = paths::sandbox_files();

        let mut by_app: BTreeMap<AppKind, Vec<(HWND, Option<String>)>> = BTreeMap::new();
        for (hwnd, app, title) in candidates {
            let facts = win::discover::window_facts(hwnd);
            if !filter::is_document_window(&facts) {
                continue;
            }
            let matched_path = if self.sandbox_only {
                let Some(path) =
                    filter::match_sandbox_path(&title, app, &sandbox_files, &sandbox_dir)
                else {
                    continue;
                };
                Some(path)
            } else {
                None
            };
            by_app.entry(app).or_default().push((hwnd, matched_path));
        }

        let mut adopted_total = 0usize;
        for (app, windows) in by_app {
            let mut adopted_in_app = 0usize;
            let mut groups: Vec<GroupId> = Vec::new();
            for (hwnd, matched_path) in windows {
                let raw = hwnd.0 as isize;
                let Some((gid, created_new, doc_rect)) = self.begin_adopt(app, hwnd, &monitors)
                else {
                    continue;
                };
                let register_tb = !groups.contains(&gid) && !self.taskbar_owner.contains_key(&gid);
                match adopt::adopt(hwnd, app, doc_rect, register_tb, &mut self.persisted) {
                    Ok(tab) => {
                        self.finish_adopt(app, tab, None, matched_path);
                        if !groups.contains(&gid) {
                            groups.push(gid);
                        }
                        adopted_in_app += 1;
                    }
                    Err(e) => {
                        eprintln!("không nhận được cửa sổ HWND 0x{raw:X} ({e})");
                        self.abandon_adopt(gid, raw, created_new);
                    }
                }
            }

            if adopted_in_app > 0 {
                self.update_watched_hwnds();
                for gid in groups {
                    self.sync_group(gid);
                }
                if !self.sandbox_only {
                    self.path_resolver.request(app, self.com_hints(app));
                }
                adopted_total += adopted_in_app;
            }
        }

        Ok(adopted_total)
    }

    pub(super) fn ensure_frame(
        &mut self,
        gid: GroupId,
        seed_hwnd: HWND,
        monitors: &[layout::Rect],
        placement: FramePlacement,
    ) -> windows::core::Result<()> {
        if let Some(frame) = self.frames.get(&gid) {
            if frame.restore_if_minimized(false) {
                self.last_minimized.remove(&gid);
            }
            return Ok(());
        }
        let Some(app) = self.group_app(gid) else {
            return Err(E_INVALIDARG.into());
        };
        let frame = Frame::create(app)?;
        let dpi = frame.dpi();
        match placement {
            FramePlacement::Remembered => {
                // Default: the tab group always opens maximized (full work area). The
                // remembered or seed rect is only used as the restore geometry and to pick
                // the monitor. Only the app's oldest group has a remembered rect.
                let remembered = self
                    .persisted
                    .groups
                    .get(&app)
                    .filter(|_| self.primary_group(app).is_none_or(|p| p >= gid))
                    .map(|g| g.rect);
                let raw_rect =
                    remembered.unwrap_or_else(|| win::window::get_restore_rect(seed_hwnd));
                frame.set_geometry(fit_group_rect(raw_rect, monitors, dpi));
                frame.show_maximized();
            }
            FramePlacement::Floating(rect) => {
                frame.set_geometry(fit_group_rect(rect, monitors, dpi));
                frame.show();
            }
        }
        self.frames.insert(gid, frame);
        Ok(())
    }

    /// Puts a document window no group knows yet into `app`'s most recently used group (a
    /// new group when `app` has none) and makes sure that group has a frame. The tab is a
    /// placeholder until `finish_adopt` fills it in or `abandon_adopt` takes it back out.
    /// Returns the group, whether its frame was just created, and the document rect.
    pub(super) fn begin_adopt(
        &mut self,
        app: AppKind,
        hwnd: HWND,
        monitors: &[Rect],
    ) -> Option<(GroupId, bool, Rect)> {
        let raw = hwnd.0 as isize;
        let placeholder = Tab {
            hwnd: raw,
            title: String::new(),
            path: None,
            original: WindowStyles::default(),
            original_rect: Rect::default(),
        };
        let gid = match self.take_new_tab_target(app, Instant::now()) {
            Some(target) => self.model.add_to(target, app, placeholder)?,
            None => self.model.add(app, placeholder)?,
        };
        let created_new = !self.frames.contains_key(&gid);
        let doc_rect = self
            .ensure_frame(gid, hwnd, monitors, FramePlacement::Remembered)
            .ok()
            .and_then(|()| self.frames.get(&gid).and_then(|f| f.document_rect()));
        match doc_rect {
            Some(rect) => Some((gid, created_new, rect)),
            None => {
                self.abandon_adopt(gid, raw, created_new);
                None
            }
        }
    }

    /// The user clicked `+` on group `gid` of `app` at `now`: its new document goes there,
    /// unless the request sets `gave_up` (Office was busy and opens nothing).
    pub(super) fn remember_new_tab_target(
        &mut self,
        app: AppKind,
        gid: GroupId,
        now: Instant,
        gave_up: Arc<AtomicBool>,
    ) {
        self.new_tab_target = Some(NewTabTarget {
            app,
            group: gid,
            at: now,
            gave_up,
        });
    }

    /// The group a new `app` document window seen at `now` joins because its `+` was clicked
    /// shortly before (used once). Another app's pending target is kept.
    pub(super) fn take_new_tab_target(&mut self, app: AppKind, now: Instant) -> Option<GroupId> {
        let target = self.new_tab_target.as_ref()?;
        if now.saturating_duration_since(target.at) > NEW_TAB_TARGET_TTL
            || target.gave_up.load(Ordering::Acquire)
        {
            self.new_tab_target = None;
            return None;
        }
        if target.app != app {
            return None;
        }
        let gid = target.group;
        self.new_tab_target = None;
        self.model.group(gid).is_some().then_some(gid)
    }

    /// Fills the placeholder tab `begin_adopt` added with what `adopt::adopt` returned, the
    /// tab title cleaned from `title` (else the window title) and `path`.
    pub(super) fn finish_adopt(
        &mut self,
        app: AppKind,
        mut tab: Tab,
        title: Option<&str>,
        path: Option<String>,
    ) {
        self.clear_taskbar_tracking(tab.hwnd);
        let cleaned = clean_tab_title(title.unwrap_or(&tab.title), path.as_deref(), app);
        if !cleaned.is_empty() {
            tab.title = cleaned;
        }
        tab.path = path;
        if let Some(slot) = self.model.tab_mut(tab.hwnd) {
            *slot = tab;
        }
    }

    /// Takes back a placeholder tab whose adoption failed; a frame created for it goes too.
    pub(super) fn abandon_adopt(&mut self, gid: GroupId, raw: isize, created_new: bool) {
        self.model.remove(raw);
        if created_new && self.model.group(gid).is_none() {
            self.forget_group(gid);
        }
    }

    pub(super) fn on_window_appeared(&mut self, hwnd: HWND) {
        if self.note_possible_slideshow_window(hwnd) {
            return;
        }
        let raw = hwnd.0 as isize;
        // Already tracked: refresh title ONLY (never steal focus or call SetWindowPos!).
        // If Office renamed the window to bare "Word"/"Excel"/"PowerPoint" or empty, it just
        // closed the document and recycled the window into its hidden pool -> remove tab immediately.
        if let (Some(gid), Some(app)) = (self.model.group_of(raw), self.model.app_of(raw)) {
            if !win::window::is_window(hwnd) {
                return;
            }
            let raw_title = win::window::window_text(hwnd);
            if filter::is_bare_app_title(&raw_title) {
                self.remove_recycled_hwnd(raw);
                return;
            }
            let mut changed = false;
            if let Some(tab) = self.model.tab_mut(raw) {
                // Save As: the title names another file now, so the known path is stale.
                if tab
                    .path
                    .as_deref()
                    .is_some_and(|p| !path_names_title(p, &raw_title, app))
                {
                    tab.path = None;
                    changed = true;
                }
                let cleaned = clean_tab_title(&raw_title, tab.path.as_deref(), app);
                if !cleaned.is_empty() && tab.title != cleaned {
                    tab.title = cleaned;
                    changed = true;
                }
            }
            if changed {
                self.refresh_strip(gid);
                if !self.sandbox_only {
                    self.path_resolver.request(app, self.com_hints(app));
                }
            }
            return;
        }

        let Some(class) = win::window::window_class(hwnd) else {
            return;
        };
        let Some(app) = AppKind::from_window_class(&class) else {
            return;
        };
        if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
            return;
        }
        let facts = win::discover::window_facts(hwnd);
        if filter::is_pending_bare_window(&facts) {
            self.park_bare(app, raw);
            return;
        }
        if !filter::is_document_window(&facts) {
            return;
        }
        self.pending_bare.remove(&raw);
        let matched_path = if self.sandbox_only {
            let sandbox_dir = paths::sandbox_dir().to_string_lossy().into_owned();
            let sandbox_files = paths::sandbox_files();
            let Some(path) =
                filter::match_sandbox_path(&facts.title, app, &sandbox_files, &sandbox_dir)
            else {
                return;
            };
            Some(path)
        } else {
            None
        };

        let monitors = win::discover::display_monitors();
        let Some((gid, created_new, doc_rect)) = self.begin_adopt(app, hwnd, &monitors) else {
            return;
        };

        // An open group with a visible active tab: keep showing that tab while the new window
        // paints its first frame behind a DWM cloak (see `reveal`).
        let prev_active = if created_new {
            None
        } else {
            self.reveal_candidate_prev(gid).filter(|&p| p != raw)
        };
        let cloaked_since = self.precloaked_at.remove(&raw);
        let pre_cloaked =
            prev_active.is_some() && (cloaked_since.is_some() || cloak::request(hwnd, true));

        let register_tb = !self.taskbar_owner.contains_key(&gid);
        match adopt::adopt(hwnd, app, doc_rect, register_tb, &mut self.persisted) {
            Ok(tab) => {
                self.finish_adopt(app, tab, None, matched_path);
                // The add-in only cloaks adopted (marked) windows: retry now that it is.
                let cloaked = prev_active.is_some() && (pre_cloaked || cloak::request(hwnd, true));
                if let (true, Some(prev)) = (cloaked, prev_active) {
                    self.update_watched_hwnds();
                    self.refresh_strip(gid);
                    self.reveal.retain(|r| r.group != gid);
                    self.reveal.push(PendingReveal {
                        group: gid,
                        hwnd: raw,
                        prev_active: prev,
                        since: cloaked_since.unwrap_or_else(Instant::now),
                    });
                    if !self.sandbox_only && self.model.tab(raw).is_some_and(|t| t.path.is_none()) {
                        self.path_resolver.request(app, self.com_hints(app));
                    }
                    return;
                }
                // Spec §7.2: newly opened document becomes the active tab.
                self.model.activate(raw);
                self.update_watched_hwnds();
                self.sync_group(gid);
                if !self.sandbox_only && self.model.tab(raw).is_some_and(|t| t.path.is_none()) {
                    self.path_resolver.request(app, self.com_hints(app));
                }
            }
            Err(e) => {
                eprintln!("không nhận được cửa sổ mới HWND 0x{:X} ({e})", raw);
                if pre_cloaked || cloaked_since.is_some() {
                    cloak::uncloak_if_cloaked(hwnd);
                }
                self.abandon_adopt(gid, raw, created_new);
            }
        }
    }

    /// Parks a bare-title window until Office names its document. If it is a new document of
    /// an open group, cloak it right away so its staged first paint is never visible.
    pub(super) fn park_bare(&mut self, app: AppKind, raw: isize) {
        self.pending_bare.insert(raw);
        let prev = self
            .model
            .recent_group(app)
            .and_then(|gid| self.reveal_candidate_prev(gid));
        if self.precloaked_at.contains_key(&raw) || prev.is_none() {
            return;
        }
        if cloak::request(HWND(raw as *mut c_void), true) {
            self.precloaked_at.insert(raw, Instant::now());
        }
    }

    /// Drops a pre-cloak record and makes the window visible again if it is still cloaked.
    pub(super) fn forget_precloak(&mut self, raw: isize) {
        if self.precloaked_at.remove(&raw).is_some() {
            let hwnd = HWND(raw as *mut c_void);
            if win::window::is_window(hwnd) {
                cloak::uncloak_if_cloaked(hwnd);
            }
        }
    }

    /// Re-checks parked bare-title Office windows and adopts the ones that turned into
    /// documents in place (PowerPoint Start screen -> `"Presentation1 - PowerPoint"`).
    pub fn poll_pending_bare(&mut self) {
        if self.pending_bare.is_empty() {
            return;
        }
        let parked: Vec<isize> = self.pending_bare.iter().copied().collect();
        for raw in parked {
            let hwnd = HWND(raw as *mut c_void);
            let is_window = win::window::is_window(hwnd);
            let action = filter::pending_bare_action(
                is_window,
                is_window && win::window::is_visible(hwnd),
                self.model.app_of(raw).is_some(),
                &win::window::window_text(hwnd),
            );
            match action {
                filter::PendingBare::Keep => {}
                filter::PendingBare::Drop => {
                    self.pending_bare.remove(&raw);
                    self.forget_precloak(raw);
                }
                filter::PendingBare::Adopt => {
                    self.pending_bare.remove(&raw);
                    self.on_window_appeared(hwnd);
                    // Not adopted after all (filtered out): never leave it invisible.
                    if self.model.app_of(raw).is_none() {
                        self.forget_precloak(raw);
                    }
                }
            }
        }
    }

    /// Active tab to keep on screen while a new window of the group paints, if the group is
    /// open and that tab is really visible; `None` means adopt and show immediately.
    pub(super) fn reveal_candidate_prev(&self, gid: GroupId) -> Option<isize> {
        let frame = self.frames.get(&gid)?;
        if frame.is_minimized_group() || win::window::is_iconic(frame.hwnd()) {
            return None;
        }
        let h = self.active_doc(gid)?;
        (win::window::is_window(h)
            && win::window::is_visible(h)
            && !win::window::is_iconic(h)
            && !cloak::is_cloaked(h))
        .then_some(h.0 as isize)
    }

    /// Swaps in each newly opened document once it has had `REVEAL_MIN` to paint: one
    /// instant uncloak of the new tab plus cloak of the old one, exactly like a tab switch.
    pub fn poll_reveal(&mut self) {
        if self.reveal.is_empty() {
            return;
        }
        let now = Instant::now();
        let (due, waiting): (Vec<PendingReveal>, Vec<PendingReveal>) = self
            .reveal
            .drain(..)
            .partition(|r| now.duration_since(r.since) >= REVEAL_MIN);
        self.reveal = waiting;
        for r in due {
            let hwnd = HWND(r.hwnd as *mut c_void);
            let still_tab = self.model.group_of(r.hwnd) == Some(r.group);
            if !win::window::is_window(hwnd) || !still_tab {
                continue;
            }
            let active_now = self.active_doc(r.group).map(|h| h.0 as isize);
            if active_now == Some(r.prev_active) {
                self.model.activate(r.hwnd);
            }
            // Either reveals the new tab or (user switched meanwhile) keeps it concealed.
            self.sync_group(r.group);
        }
    }

    /// Drains async COM `FullName` lookups, enriching tracked tabs with real file paths
    /// (enabling `:2` numbering and full-path hover cards even for documents opened after
    /// Office startup or renamed via `Save As`).
    pub fn poll_resolved_paths(&mut self) {
        for (app, raw_hwnd, saved) in self.saved_checker.drain() {
            self.on_saved_state(app, raw_hwnd, saved);
        }
        for (app, windows) in self.path_resolver.drain() {
            let mut changed: BTreeSet<GroupId> = BTreeSet::new();
            for w in windows {
                if self.model.app_of(w.hwnd) != Some(app) {
                    continue;
                }
                let Some(gid) = self.model.group_of(w.hwnd) else {
                    continue;
                };
                if let Some(tab) = self.model.tab_mut(w.hwnd) {
                    let mut tab_changed = false;
                    if w.path.is_some() && tab.path != w.path {
                        tab.path = w.path.clone();
                        tab_changed = true;
                    }
                    let cleaned = clean_tab_title(&w.title, tab.path.as_deref(), app);
                    if !cleaned.is_empty() && tab.title != cleaned {
                        tab.title = cleaned;
                        tab_changed = true;
                    }
                    if tab_changed {
                        changed.insert(gid);
                    }
                }
            }
            for gid in changed {
                self.refresh_strip(gid);
            }
        }
        for raw_hwnd in self.excel_closer.drain_closed() {
            if self.model.app_of(raw_hwnd) == Some(AppKind::Excel) {
                let h = HWND(raw_hwnd as *mut c_void);
                if !win::window::is_window(h) {
                    self.remove_dead_hwnd(raw_hwnd);
                } else if !win::window::is_visible(h)
                    || filter::is_bare_app_title(&win::window::window_text(h))
                {
                    self.remove_recycled_hwnd(raw_hwnd);
                }
            }
        }
    }
}
