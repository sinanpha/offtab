use std::collections::{BTreeMap, BTreeSet};
use std::ffi::c_void;
use std::path::Path;
use std::time::{Duration, Instant};

use offtab_core::app::AppKind;
use offtab_core::filter;
use offtab_core::ipc::ClientMsg;
use offtab_core::layout::{self, Rect, STRIP_HEIGHT_DIP};
use offtab_core::model::{Group, Model, Tab, TabState};
use offtab_core::state::{self, GroupGeometry, PersistedState};
use windows::core::{w, IUnknown, Interface, GUID, PCWSTR};
use windows::Win32::Foundation::HWND;
use windows::Win32::System::Com::{
    CLSIDFromProgID, CoInitializeEx, CoUninitialize, IDispatch, COINIT_APARTMENTTHREADED,
    DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPPARAMS,
};
use windows::Win32::System::Ole::GetActiveObject;
use windows::Win32::System::Variant::{VariantClear, VARIANT, VT_DISPATCH};
use windows::Win32::UI::Shell::ShellExecuteW;
use windows::Win32::UI::WindowsAndMessaging::{
    IsZoomed, ShowWindow, SW_MAXIMIZE, SW_MINIMIZE, SW_RESTORE, SW_SHOWNORMAL,
};

use crate::adopt;
use crate::frame::{Frame, FrameMsg};
use crate::ipc::IpcEvent;
use crate::paths;
use crate::watch::WatchEvent;
use crate::win;

/// Win32 window class created by PowerPoint when running a full-screen Slide Show.
pub(crate) const PPT_SLIDESHOW_CLASS: &str = "screenClass";

pub(crate) fn is_ppt_slideshow_class(class: &str) -> bool {
    class == PPT_SLIDESHOW_CLASS
}

/// Connects `offtab_core::model::Model` with live `Frame` windows and Office document windows.
pub struct App {
    model: Model,
    frames: BTreeMap<AppKind, Frame>,
    persisted: PersistedState,
    sandbox_only: bool,
    ppt_slideshow_windows: BTreeSet<isize>,
    ppt_slideshow_suspended: bool,
    ppt_suspended_hwnds: Vec<isize>,
    ppt_suspended_active: Option<isize>,
    connected_clients: BTreeSet<(u32, AppKind)>,
    ever_had_ipc_client: bool,
    last_moved_fix: BTreeMap<isize, (Rect, Instant)>,
    last_minimized: BTreeMap<AppKind, (isize, Instant)>,
    taskbar_owner: BTreeMap<AppKind, isize>,
    taskbar_hidden: BTreeSet<isize>,
}

impl App {
    pub fn new(sandbox_only: bool, persisted: PersistedState) -> Self {
        Self {
            model: Model::new(),
            frames: BTreeMap::new(),
            persisted,
            sandbox_only,
            ppt_slideshow_windows: BTreeSet::new(),
            ppt_slideshow_suspended: false,
            ppt_suspended_hwnds: Vec::new(),
            ppt_suspended_active: None,
            connected_clients: BTreeSet::new(),
            ever_had_ipc_client: false,
            last_moved_fix: BTreeMap::new(),
            last_minimized: BTreeMap::new(),
            taskbar_owner: BTreeMap::new(),
            taskbar_hidden: BTreeSet::new(),
        }
    }

    fn clear_taskbar_tracking(&mut self, app: AppKind, raw: isize) {
        self.taskbar_hidden.remove(&raw);
        if self.taskbar_owner.get(&app) == Some(&raw) {
            self.taskbar_owner.remove(&app);
        }
    }

    fn update_watched_hwnds(&self) {
        let mut hwnds: Vec<isize> = Vec::new();
        for app in self.model.apps() {
            if let Some(group) = self.model.group(app) {
                for tab in &group.tabs {
                    hwnds.push(tab.hwnd);
                }
            }
        }
        hwnds.extend(self.ppt_slideshow_windows.iter().copied());
        crate::watch::set_tracked_hwnds(hwnds);
    }

    fn persist_group_geometry(&mut self, app: AppKind) {
        let Some(frame) = self.frames.get(&app) else {
            return;
        };
        let rect = win::window::get_restore_rect(frame.hwnd());
        let maximized = frame.is_maximized();
        if rect.width() > 0 && rect.height() > 0 {
            self.persisted
                .groups
                .insert(app, GroupGeometry { rect, maximized });
            if let Err(e) = state::save(&paths::state_file(), &self.persisted) {
                eprintln!("không lưu được vị trí nhóm {app:?} ({e})");
            }
        }
    }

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
            let mut to_attach = Vec::new();
            let mut to_detach = Vec::new();
            for (hwnd, matched_path) in windows {
                let remembered_detached = matched_path
                    .as_deref()
                    .is_some_and(|p| contains_detached_path(&self.persisted.detached_paths, p));
                if remembered_detached {
                    to_detach.push((hwnd, matched_path));
                } else {
                    to_attach.push((hwnd, matched_path));
                }
            }

            for (hwnd, matched_path) in to_detach {
                self.add_detached_window(app, hwnd, matched_path);
            }

            if to_attach.is_empty() {
                continue;
            }

            if self.ensure_frame(app, to_attach[0].0, &monitors).is_err() {
                continue;
            }
            let Some(doc_rect) = self.frames.get(&app).and_then(|f| f.document_rect()) else {
                continue;
            };

            let mut adopted_in_app = 0usize;
            for (hwnd, matched_path) in to_attach {
                match adopt::adopt(hwnd, app, doc_rect, &mut self.persisted) {
                    Ok(mut tab) => {
                        self.clear_taskbar_tracking(app, tab.hwnd);
                        tab.title = clean_tab_title(&tab.title, matched_path.as_deref(), app);
                        tab.path = matched_path;
                        self.model.add(app, tab);
                        adopted_in_app += 1;
                    }
                    Err(e) => {
                        eprintln!("không nhận được cửa sổ HWND 0x{:X} ({e})", hwnd.0 as isize);
                    }
                }
            }

            if adopted_in_app > 0 {
                self.update_watched_hwnds();
                self.sync_group(app);
                adopted_total += adopted_in_app;
            } else {
                self.frames.remove(&app);
            }
        }

        Ok(adopted_total)
    }

    fn add_detached_window(&mut self, app: AppKind, hwnd: HWND, path: Option<String>) {
        // Task 12 Step 4: remembered detached document is tracked without touching its styles.
        let raw_title = win::window::window_text(hwnd);
        let tab = Tab {
            hwnd: hwnd.0 as isize,
            title: clean_tab_title(&raw_title, path.as_deref(), app),
            path,
            original: win::window::get_styles(hwnd),
            original_rect: win::window::get_restore_rect(hwnd),
            state: TabState::Detached,
        };
        self.model.add(app, tab);
        self.update_watched_hwnds();
    }

    fn ensure_frame(
        &mut self,
        app: AppKind,
        seed_hwnd: HWND,
        monitors: &[layout::Rect],
    ) -> windows::core::Result<()> {
        if let Some(frame) = self.frames.get(&app) {
            if frame.restore_if_minimized(false) {
                self.last_minimized.remove(&app);
            }
            return Ok(());
        }
        let frame = Frame::create(app)?;
        let dpi = frame.dpi();

        // Default: the tab group always opens maximized (full work area). The remembered or
        // seed rect is only used as the restore geometry and to pick the monitor.
        let raw_rect = match self.persisted.groups.get(&app) {
            Some(g) => g.rect,
            None => win::window::get_restore_rect(seed_hwnd),
        };
        let start_maximized = true;
        let mut group_rect = layout::clamp_to_monitors(raw_rect, monitors);
        let min_w = layout::scale(480, dpi);
        let min_h = layout::scale(STRIP_HEIGHT_DIP + 240, dpi);
        if group_rect.width() < min_w {
            group_rect.right = group_rect.left + min_w;
        }
        if group_rect.height() < min_h {
            group_rect.bottom = group_rect.top + min_h;
        }
        group_rect = layout::clamp_to_monitors(group_rect, monitors);
        frame.set_geometry(group_rect);
        if start_maximized {
            frame.show_maximized();
        } else {
            frame.show();
        }
        self.frames.insert(app, frame);
        Ok(())
    }

    /// Handles a `WatchEvent` delivered by `watch::install` on the UI thread.
    pub fn handle_watch_event(&mut self, ev: WatchEvent) {
        match ev {
            WatchEvent::Appeared(hwnd) => self.on_window_appeared(hwnd),
            WatchEvent::Hidden(hwnd) => self.on_window_hidden(hwnd),
            WatchEvent::Destroyed(hwnd) => self.remove_dead_hwnd(hwnd.0 as isize),
            WatchEvent::Foreground(hwnd) => self.on_foreground(hwnd),
            WatchEvent::Minimized(hwnd) => self.on_minimized(hwnd),
            WatchEvent::Restored(hwnd) => self.on_restored(hwnd),
            WatchEvent::Moved(hwnd) => self.on_moved(hwnd),
        }
    }

    fn on_window_appeared(&mut self, hwnd: HWND) {
        if self.note_possible_slideshow_window(hwnd) {
            return;
        }
        let raw = hwnd.0 as isize;
        // Already tracked: refresh title ONLY (never steal focus or call SetWindowPos!).
        // If Office renamed the window to bare "Word"/"Excel"/"PowerPoint" or empty, it just
        // closed the document and recycled the window into its hidden pool -> remove tab immediately.
        if let Some(app) = self.model.app_of(raw) {
            if !win::window::is_window(hwnd) {
                return;
            }
            let raw_title = win::window::window_text(hwnd);
            if filter::is_bare_app_title(&raw_title) {
                self.remove_recycled_hwnd(raw);
                return;
            }
            let mut changed = false;
            if let Some(group) = self.model.group_mut(app) {
                if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == raw) {
                    let cleaned = clean_tab_title(&raw_title, tab.path.as_deref(), app);
                    if !cleaned.is_empty() && tab.title != cleaned {
                        tab.title = cleaned;
                        changed = true;
                    }
                }
            }
            if changed {
                self.refresh_strip(app);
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
        if !filter::is_document_window(&facts) {
            return;
        }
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

        // Remember detached documents across sessions: never touch their styles or taskbar.
        if matched_path
            .as_deref()
            .is_some_and(|p| contains_detached_path(&self.persisted.detached_paths, p))
        {
            self.add_detached_window(app, hwnd, matched_path);
            if self.frames.contains_key(&app) {
                self.sync_group(app);
            }
            return;
        }

        let monitors = win::discover::display_monitors();
        let created_new = !self.frames.contains_key(&app);
        if self.ensure_frame(app, hwnd, &monitors).is_err() {
            return;
        }
        let Some(doc_rect) = self.frames.get(&app).and_then(|f| f.document_rect()) else {
            return;
        };

        match adopt::adopt(hwnd, app, doc_rect, &mut self.persisted) {
            Ok(mut tab) => {
                self.clear_taskbar_tracking(app, raw);
                tab.title = clean_tab_title(&tab.title, matched_path.as_deref(), app);
                tab.path = matched_path;
                self.model.add(app, tab);
                // Spec §7.2: newly opened document becomes the active tab.
                self.model.activate(raw);
                self.update_watched_hwnds();
                self.sync_group(app);
            }
            Err(e) => {
                eprintln!("không nhận được cửa sổ mới HWND 0x{:X} ({e})", raw);
                if created_new && self.model.group(app).is_none() {
                    self.frames.remove(&app);
                }
            }
        }
    }

    fn on_window_hidden(&mut self, hwnd: HWND) {
        let raw = hwnd.0 as isize;
        if self.ppt_slideshow_windows.remove(&raw) {
            self.reconcile_ppt_slideshow();
            return;
        }
        let Some(app) = self.model.app_of(raw) else {
            return;
        };
        // OffTab never hides the active document unless the Frame itself is minimized.
        // If Office hides the active document (or any tab whose title became bare "Word"),
        // Office closed that document and recycled the window into its internal pool.
        let frame_open = self
            .frames
            .get(&app)
            .is_some_and(|f| !f.is_minimized_group());
        if !frame_open {
            return;
        }
        let is_active_attached = self
            .model
            .group(app)
            .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
            .is_some_and(|t| t.hwnd == raw && t.state == TabState::Attached);
        let title_is_bare = win::window::is_window(hwnd)
            && filter::is_bare_app_title(&win::window::window_text(hwnd));
        if win::window::is_visible(hwnd) && !title_is_bare {
            return;
        }
        if is_active_attached || title_is_bare {
            self.remove_recycled_hwnd(raw);
        }
    }

    fn remove_recycled_hwnd(&mut self, raw: isize) {
        let Some(app) = self.model.app_of(raw) else {
            return;
        };
        let Some(tab) = self.model.remove(raw) else {
            return;
        };
        self.last_moved_fix.remove(&raw);
        self.clear_taskbar_tracking(app, raw);
        if tab.state == TabState::Attached {
            adopt::release_recycled(&tab, &mut self.persisted);
        } else {
            let before = self.persisted.orphans.len();
            self.persisted.orphans.retain(|o| o.hwnd != raw);
            if self.persisted.orphans.len() != before {
                let _ = state::save(&paths::state_file(), &self.persisted);
            }
        }
        self.update_watched_hwnds();
        if self.model.group(app).is_none() || self.model.attached(app).next().is_none() {
            self.persist_group_geometry(app);
            self.frames.remove(&app);
            self.last_minimized.remove(&app);
        } else {
            self.sync_group(app);
        }
    }

    fn remove_dead_hwnd(&mut self, raw: isize) {
        if self.ppt_slideshow_windows.remove(&raw) {
            self.reconcile_ppt_slideshow();
            return;
        }
        let Some(app) = self.model.app_of(raw) else {
            return;
        };
        // Review Focus #1: never call set_styles on a destroyed handle.
        self.model.remove(raw);
        self.last_moved_fix.remove(&raw);
        self.clear_taskbar_tracking(app, raw);
        self.update_watched_hwnds();
        let before = self.persisted.orphans.len();
        self.persisted.orphans.retain(|o| o.hwnd != raw);
        if self.persisted.orphans.len() != before {
            if let Err(e) = state::save(&paths::state_file(), &self.persisted) {
                eprintln!("không lưu được trạng thái sau khi gỡ cửa sổ đã đóng ({e})");
            }
        }
        if self.model.group(app).is_none() || self.model.attached(app).next().is_none() {
            self.persist_group_geometry(app);
            self.frames.remove(&app);
            self.last_minimized.remove(&app);
        } else {
            self.sync_group(app);
        }
    }

    fn on_foreground(&mut self, hwnd: HWND) {
        if self.note_possible_slideshow_window(hwnd) {
            return;
        }
        self.reconcile_ppt_slideshow();

        // When our Frame becomes foreground (e.g. clicking the Word/Excel/PPT taskbar button
        // or dragging the strip), lift its active Office document immediately behind Frame
        // so both rise together above other apps (Frame is hollow below the strip!).
        // Skip when the frame already has a queued click (`SelectTab`/`CloseTab`), so we do
        // not race with `poll_frames()` activating or closing the document.
        if let Some((&app, frame)) = self.frames.iter().find(|(_, f)| f.hwnd() == hwnd) {
            if !(app == AppKind::PowerPoint && self.ppt_slideshow_suspended)
                && !win::window::is_iconic(frame.hwnd())
            {
                let active_doc = self
                    .model
                    .group(app)
                    .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                    .filter(|t| t.state == TabState::Attached)
                    .map(|t| HWND(t.hwnd as *mut c_void));
                if let Some(doc) = active_doc {
                    if win::window::is_window(doc) {
                        if win::window::is_iconic(doc) {
                            // `Frame` is a WS_EX_TOOLWINDOW (not on taskbar/Alt+Tab), so receiving
                            // foreground while `active_doc` is iconic means `active_doc` just
                            // minimized externally and Windows bounced focus to `Frame`. Hide the
                            // strip cleanly instead of un-minimizing `doc`.
                            frame.hide_for_minimize();
                            self.last_minimized
                                .insert(app, (doc.0 as isize, Instant::now()));
                            return;
                        }
                        if win::window::is_foreground(hwnd) && !frame.has_pending_msgs() {
                            if !win::window::is_visible(doc) {
                                if let Some(dr) = frame.document_rect() {
                                    win::window::show_and_place_behind_async(doc, frame.hwnd(), dr);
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
        if let Some((app, owner_hwnd)) = self.find_managed_owner(hwnd) {
            if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
                return;
            }
            let frame_open = self
                .frames
                .get(&app)
                .is_some_and(|f| !f.is_minimized_group());
            let prev_active_doc = self
                .model
                .group(app)
                .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                .filter(|t| t.state == TabState::Attached)
                .map(|t| HWND(t.hwnd as *mut c_void));
            if let Some(prev) = prev_active_doc {
                if frame_open && prev != owner_hwnd && win::window::is_iconic(prev) {
                    // Active tab just minimized externally (e.g. clicked pinned dock/taskbar icon)
                    // and Windows bounced focus to an inactive visible tab behind it. Hide the strip
                    // and inactive tabs instead of switching away from the minimized active tab.
                    if let Some(frame) = self.frames.get(&app) {
                        frame.hide_for_minimize();
                    }
                    self.last_minimized
                        .insert(app, (prev.0 as isize, Instant::now()));
                    return;
                }
            }
            let recently_minimized = self.last_minimized.get(&app).is_some_and(|&(min_raw, at)| {
                at.elapsed() < Duration::from_millis(500)
                    && win::window::is_iconic(HWND(min_raw as *mut c_void))
            });
            if recently_minimized {
                // Stale focus event (either for the just-minimized active tab itself or a
                // fallback bounce onto an inactive tab behind it) while the active tab is still
                // iconic. Keep the minimized active tab intact.
                if let Some(frame) = self.frames.get(&app) {
                    frame.hide_for_minimize();
                }
                return;
            }
            let frame_was_minimized = self
                .frames
                .get(&app)
                .is_some_and(|f| f.restore_if_minimized(false));
            if frame_was_minimized {
                self.last_minimized.remove(&app);
            }
            let owner_hidden =
                !win::window::is_visible(owner_hwnd) || win::window::is_iconic(owner_hwnd);
            let needs_switch = self
                .model
                .group(app)
                .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                .map(|t| t.hwnd != owner_hwnd.0 as isize)
                .unwrap_or(true);
            if needs_switch {
                self.model.activate(owner_hwnd.0 as isize);
            }
            if frame_was_minimized || owner_hidden || needs_switch {
                self.sync_group(app);
                if hwnd != owner_hwnd && win::window::is_window(hwnd) {
                    win::window::set_foreground(hwnd);
                }
            } else if let Some(frame) = self.frames.get(&app) {
                if !win::window::is_iconic(frame.hwnd()) {
                    // Lift the tab strip right behind the Office window (and behind its dialogs).
                    win::window::place_behind(frame.hwnd(), owner_hwnd);
                }
            }
            return;
        }

        // Foreground moved to another app (e.g. Chrome) or a Detached window: keep every frame
        // tucked behind its own active doc so it never floats over other apps, while preserving
        // its taskbar button.
        for (&app, frame) in &self.frames {
            if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
                continue;
            }
            if frame.is_minimized_group() {
                continue;
            }
            let active_doc = self
                .model
                .group(app)
                .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                .filter(|t| t.state == TabState::Attached)
                .map(|t| HWND(t.hwnd as *mut c_void));
            if let Some(doc) = active_doc {
                if win::window::is_window(doc) {
                    win::window::place_behind(frame.hwnd(), doc);
                }
            }
        }
    }

    fn on_minimized(&mut self, hwnd: HWND) {
        let raw = hwnd.0 as isize;
        let Some(app) = self.model.app_of(raw) else {
            return;
        };
        let is_active_attached = self
            .model
            .group(app)
            .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
            .map(|t| t.hwnd == raw && t.state == TabState::Attached)
            .unwrap_or(false);
        if !is_active_attached {
            return;
        }
        if let Some(frame) = self.frames.get(&app) {
            frame.hide_for_minimize();
            self.last_minimized.insert(app, (raw, Instant::now()));
        }
    }

    fn on_restored(&mut self, hwnd: HWND) {
        let raw = hwnd.0 as isize;
        let Some(app) = self.model.app_of(raw) else {
            return;
        };
        let is_attached = self
            .model
            .tab(raw)
            .map(|t| t.state == TabState::Attached)
            .unwrap_or(false);
        if !is_attached {
            return;
        }
        self.last_minimized.remove(&app);
        if let Some(frame) = self.frames.get(&app) {
            frame.restore_if_minimized(false);
        }
        self.model.activate(raw);
        self.sync_group(app);
    }

    fn on_moved(&mut self, hwnd: HWND) {
        let raw = hwnd.0 as isize;
        let Some(app) = self.model.app_of(raw) else {
            return;
        };
        if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
            return;
        }
        let is_active_attached = self
            .model
            .group(app)
            .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
            .map(|t| t.hwnd == raw && t.state == TabState::Attached)
            .unwrap_or(false);
        if !is_active_attached {
            return;
        }
        let Some(frame) = self.frames.get(&app) else {
            return;
        };
        if frame.is_in_size_move()
            || win::window::is_iconic(frame.hwnd())
            || win::window::is_iconic(hwnd)
        {
            return;
        }
        let Some(expected) = frame.document_rect() else {
            return;
        };
        let Some(actual) = win::window::get_rect(hwnd) else {
            return;
        };
        if rects_close(actual, expected, 2) {
            return;
        }
        let now = Instant::now();
        if let Some((prev_rect, prev_at)) = self.last_moved_fix.get(&raw) {
            if *prev_rect == expected && now.duration_since(*prev_at) < Duration::from_millis(250) {
                return;
            }
        }
        self.last_moved_fix.insert(raw, (expected, now));
        win::window::set_rect_async(hwnd, expected);
    }

    /// Resolves whether `hwnd` is a managed `Attached` tab or a dialog owned by one.
    fn find_managed_owner(&self, hwnd: HWND) -> Option<(AppKind, HWND)> {
        let mut cur = hwnd;
        for _ in 0..8 {
            let raw = cur.0 as isize;
            if let Some(app) = self.model.app_of(raw) {
                if self
                    .model
                    .tab(raw)
                    .map(|t| t.state == TabState::Attached)
                    .unwrap_or(false)
                {
                    return Some((app, cur));
                }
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
        if let Some(root) = win::window::root_owner(hwnd) {
            let raw = root.0 as isize;
            if let Some(app) = self.model.app_of(raw) {
                if self
                    .model
                    .tab(raw)
                    .map(|t| t.state == TabState::Attached)
                    .unwrap_or(false)
                {
                    return Some((app, root));
                }
            }
        }
        None
    }

    fn note_possible_slideshow_window(&mut self, hwnd: HWND) -> bool {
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

    fn reconcile_ppt_slideshow(&mut self) {
        self.ppt_slideshow_windows.retain(|&raw| {
            let h = HWND(raw as *mut c_void);
            win::window::is_window(h) && win::window::is_visible(h)
        });
        if self.ppt_slideshow_windows.is_empty() && self.ppt_slideshow_suspended {
            self.resume_powerpoint_after_slideshow();
        }
    }

    /// Spec §9 / Task 13 Step 3: temporarily releases PowerPoint windows and hides the
    /// PowerPoint tab strip during full-screen slide show, leaving Word and Excel untouched.
    pub(crate) fn suspend_powerpoint_for_slideshow(&mut self) {
        if self.ppt_slideshow_suspended {
            return;
        }
        let attached: Vec<Tab> = self.model.attached(AppKind::PowerPoint).cloned().collect();
        if attached.is_empty() {
            return;
        }
        let prev_active = self
            .model
            .group(AppKind::PowerPoint)
            .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
            .map(|t| t.hwnd);

        self.ppt_slideshow_suspended = true;
        self.ppt_suspended_hwnds = attached.iter().map(|t| t.hwnd).collect();
        self.ppt_suspended_active = prev_active;

        if let Some(frame) = self.frames.get(&AppKind::PowerPoint) {
            frame.set_active_doc(None);
            frame.hide();
        }
        self.taskbar_owner.remove(&AppKind::PowerPoint);
        for tab in &attached {
            self.taskbar_hidden.remove(&tab.hwnd);
            adopt::release(tab, &mut self.persisted);
        }
    }

    /// Re-adopts previously suspended PowerPoint windows and restores the PowerPoint tab strip
    /// once full-screen slide show exits.
    pub(crate) fn resume_powerpoint_after_slideshow(&mut self) {
        if !self.ppt_slideshow_suspended {
            return;
        }
        self.ppt_slideshow_suspended = false;
        let suspended = std::mem::take(&mut self.ppt_suspended_hwnds);
        let prev_active = self.ppt_suspended_active.take();

        let live: Vec<HWND> = suspended
            .into_iter()
            .filter(|&raw| {
                self.model
                    .tab(raw)
                    .map(|t| t.state == TabState::Attached)
                    .unwrap_or(false)
            })
            .map(|raw| HWND(raw as *mut c_void))
            .filter(|&h| win::window::is_window(h))
            .collect();

        if live.is_empty() {
            if self.model.attached(AppKind::PowerPoint).next().is_none() {
                self.frames.remove(&AppKind::PowerPoint);
            }
            return;
        }

        let monitors = win::discover::display_monitors();
        if self
            .ensure_frame(AppKind::PowerPoint, live[0], &monitors)
            .is_err()
        {
            return;
        }
        let Some(doc_rect) = self
            .frames
            .get(&AppKind::PowerPoint)
            .and_then(|f| f.document_rect())
        else {
            return;
        };

        for hwnd in live {
            let raw = hwnd.0 as isize;
            if let Ok(fresh) =
                adopt::adopt(hwnd, AppKind::PowerPoint, doc_rect, &mut self.persisted)
            {
                self.clear_taskbar_tracking(AppKind::PowerPoint, raw);
                if let Some(group) = self.model.group_mut(AppKind::PowerPoint) {
                    if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == raw) {
                        tab.title =
                            clean_tab_title(&fresh.title, tab.path.as_deref(), AppKind::PowerPoint);
                        tab.original = fresh.original;
                        tab.original_rect = fresh.original_rect;
                    }
                }
            }
        }

        if let Some(active_hwnd) = prev_active {
            self.model.activate(active_hwnd);
        }
        if let Some(frame) = self.frames.get(&AppKind::PowerPoint) {
            frame.show();
        }
        self.sync_group(AppKind::PowerPoint);
    }

    /// Handles a message or lifecycle notification from `ipc::IpcServer` (add-in DLL).
    pub fn handle_ipc_event(&mut self, ev: IpcEvent) {
        match ev {
            IpcEvent::Client(ClientMsg::Hello { pid, app }) => {
                self.connected_clients.insert((pid, app));
                self.ever_had_ipc_client = true;
            }
            IpcEvent::Client(ClientMsg::WindowOpened {
                app,
                hwnd: raw,
                title,
                path,
                ..
            }) => {
                if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
                    return;
                }
                let hwnd = HWND(raw as *mut c_void);
                if !win::window::is_window(hwnd)
                    || !win::window::is_visible(hwnd)
                    || win::process::is_low_integrity(hwnd)
                {
                    return;
                }
                if filter::is_bare_app_title(&title)
                    && filter::is_bare_app_title(&win::window::window_text(hwnd))
                {
                    return;
                }
                if self.sandbox_only {
                    let sandbox_dir = paths::sandbox_dir().to_string_lossy().into_owned();
                    let ok = path
                        .as_deref()
                        .is_some_and(|p| filter::is_path_in_sandbox(p, &sandbox_dir));
                    if !ok {
                        return;
                    }
                }

                // Already tracked: enrich with exact title & path from Office object model
                // (refresh strip only — never steal focus or re-run SetWindowPos).
                if let Some(existing_app) = self.model.app_of(raw) {
                    if let Some(group) = self.model.group_mut(existing_app) {
                        if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == raw) {
                            if path.is_some() {
                                tab.path = path;
                            }
                            let cleaned =
                                clean_tab_title(&title, tab.path.as_deref(), existing_app);
                            if !cleaned.is_empty() {
                                tab.title = cleaned;
                            }
                        }
                    }
                    self.refresh_strip(existing_app);
                    return;
                }

                if path
                    .as_deref()
                    .is_some_and(|p| contains_detached_path(&self.persisted.detached_paths, p))
                {
                    self.add_detached_window(app, hwnd, path);
                    if self.frames.contains_key(&app) {
                        self.refresh_strip(app);
                    }
                    return;
                }

                let monitors = win::discover::display_monitors();
                let created_new = !self.frames.contains_key(&app);
                if self.ensure_frame(app, hwnd, &monitors).is_err() {
                    return;
                }
                let Some(doc_rect) = self.frames.get(&app).and_then(|f| f.document_rect()) else {
                    return;
                };

                match adopt::adopt(hwnd, app, doc_rect, &mut self.persisted) {
                    Ok(mut tab) => {
                        self.clear_taskbar_tracking(app, raw);
                        let cleaned = clean_tab_title(&title, path.as_deref(), app);
                        if !cleaned.is_empty() {
                            tab.title = cleaned;
                        }
                        tab.path = path;
                        self.model.add(app, tab);
                        self.model.activate(raw);
                        self.update_watched_hwnds();
                        self.sync_group(app);
                    }
                    Err(e) => {
                        eprintln!("không nhận được cửa sổ từ add-in HWND 0x{:X} ({e})", raw);
                        if created_new && self.model.group(app).is_none() {
                            self.frames.remove(&app);
                        }
                    }
                }
            }
            IpcEvent::Client(ClientMsg::WindowTitleChanged {
                hwnd: raw,
                title,
                path,
            }) => {
                if path.is_none() && filter::is_bare_app_title(&title) {
                    self.remove_recycled_hwnd(raw);
                    return;
                }
                if let Some(app) = self.model.app_of(raw) {
                    let mut changed = false;
                    if let Some(group) = self.model.group_mut(app) {
                        if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == raw) {
                            if path.is_some() && tab.path != path {
                                tab.path = path;
                                changed = true;
                            }
                            let cleaned = clean_tab_title(&title, tab.path.as_deref(), app);
                            if !cleaned.is_empty() && tab.title != cleaned {
                                tab.title = cleaned;
                                changed = true;
                            }
                        }
                    }
                    if changed {
                        self.refresh_strip(app);
                    }
                }
            }
            IpcEvent::Client(ClientMsg::WindowActivated { hwnd: raw }) => {
                if let Some(app) = self.model.app_of(raw) {
                    if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
                        return;
                    }
                    let frame_was_minimized = self
                        .frames
                        .get(&app)
                        .is_some_and(|f| f.restore_if_minimized(false));
                    if frame_was_minimized {
                        self.last_minimized.remove(&app);
                    }
                    let hwnd = HWND(raw as *mut c_void);
                    let needs_show = !win::window::is_visible(hwnd) || win::window::is_iconic(hwnd);
                    let switched = self.model.activate(raw);
                    if switched || frame_was_minimized || needs_show {
                        self.sync_group(app);
                    }
                }
            }
            IpcEvent::Client(ClientMsg::WindowClosed { hwnd: raw }) => {
                if !win::window::is_window(HWND(raw as *mut c_void)) {
                    self.remove_dead_hwnd(raw);
                }
            }
            IpcEvent::Client(ClientMsg::Bye { pid })
            | IpcEvent::ClientDisconnected { pid, .. }
            | IpcEvent::ProcessExited { pid, .. } => {
                self.connected_clients.retain(|&(p, _)| p != pid);
                self.prune_closed_tabs();
            }
        }
    }

    pub fn has_ipc_clients(&self) -> bool {
        !self.connected_clients.is_empty()
    }

    pub fn ever_had_ipc_client(&self) -> bool {
        self.ever_had_ipc_client
    }

    pub fn has_active_work(&self) -> bool {
        !self.frames.is_empty() || !self.model.is_empty()
    }

    /// Drains queued `FrameMsg`s from any live frame with pending user actions and dispatches
    /// them. Zero-allocation fast path when no clicks are queued; periodic dead-tab pruning is
    /// driven separately by `WM_TIMER` and WinEvent/IPC notifications.
    pub fn poll_frames(&mut self) -> bool {
        if !self.frames.values().any(Frame::has_pending_msgs) {
            return self.has_active_work();
        }
        let pending: Vec<(AppKind, Vec<FrameMsg>)> = self
            .frames
            .iter()
            .filter(|(_, frame)| frame.has_pending_msgs())
            .map(|(&app, frame)| (app, frame.drain_msgs()))
            .collect();
        for (app, msgs) in pending {
            for msg in msgs {
                self.handle(app, msg);
            }
        }
        self.has_active_work()
    }

    /// Removes tabs whose Office `HWND` is no longer a valid window, clears their orphan
    /// records from `state.json`, and drops any app frame whose group became empty.
    pub fn prune_closed_tabs(&mut self) {
        self.reconcile_ppt_slideshow();
        let mut orphans_changed = false;
        let mut modified_apps = Vec::new();

        for app in self.model.apps() {
            let (dead, recycled): (Vec<isize>, Vec<isize>) = self
                .model
                .group(app)
                .map(|g| {
                    let mut dead = Vec::new();
                    let mut recycled = Vec::new();
                    for t in &g.tabs {
                        let h = HWND(t.hwnd as *mut c_void);
                        if !win::window::is_window(h) {
                            dead.push(t.hwnd);
                        } else if t.state == TabState::Attached
                            && filter::is_bare_app_title(&win::window::window_text(h))
                        {
                            recycled.push(t.hwnd);
                        }
                    }
                    (dead, recycled)
                })
                .unwrap_or_default();
            if dead.is_empty() && recycled.is_empty() {
                continue;
            }
            for hwnd in dead {
                self.model.remove(hwnd);
                self.last_moved_fix.remove(&hwnd);
                self.clear_taskbar_tracking(app, hwnd);
                let before = self.persisted.orphans.len();
                self.persisted.orphans.retain(|o| o.hwnd != hwnd);
                if self.persisted.orphans.len() != before {
                    orphans_changed = true;
                }
            }
            for hwnd in recycled {
                if let Some(tab) = self.model.remove(hwnd) {
                    self.last_moved_fix.remove(&hwnd);
                    self.clear_taskbar_tracking(app, hwnd);
                    adopt::release_recycled(&tab, &mut self.persisted);
                }
            }
            modified_apps.push(app);
        }

        if !modified_apps.is_empty() {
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

        for app in modified_apps {
            if self.model.group(app).is_none() || self.model.attached(app).next().is_none() {
                self.frames.remove(&app);
            } else {
                self.sync_group(app);
            }
        }
    }

    fn tab_at_visual_index(&self, app: AppKind, visual_index: usize) -> Option<(usize, &Tab)> {
        let group = self.model.group(app)?;
        let order = visual_order(group);
        let &model_idx = order.get(visual_index)?;
        Some((model_idx, &group.tabs[model_idx]))
    }

    /// Handles a user interaction from one app's tab strip frame.
    pub fn handle(&mut self, app: AppKind, msg: FrameMsg) {
        match msg {
            FrameMsg::SelectTab(visual_index) => {
                let target = self
                    .tab_at_visual_index(app, visual_index)
                    .map(|(_, t)| (t.hwnd, t.state));
                if let Some((hwnd, state)) = target {
                    if self.model.activate(hwnd) {
                        self.sync_group(app);
                    } else if state == TabState::Attached {
                        // Already active tab clicked: return keyboard focus straight to Office.
                        let h = HWND(hwnd as *mut c_void);
                        if win::window::is_window(h) {
                            win::window::set_foreground(h);
                        }
                    }
                }
            }
            FrameMsg::CloseTab(visual_index) => {
                // Never remove the tab from `Model` here: Office may show "Save changes?"
                // and the user may click Cancel. Removal happens on HIDE/NAMECHANGE/DESTROY.
                let active_idx = self.model.group(app).and_then(|g| g.active);
                let target = self
                    .tab_at_visual_index(app, visual_index)
                    .map(|(model_idx, tab)| (tab.hwnd, tab.state, active_idx != Some(model_idx)));
                if let Some((raw_hwnd, state, is_inactive)) = target {
                    let hwnd = HWND(raw_hwnd as *mut c_void);
                    if state == TabState::Attached {
                        if is_inactive && self.model.activate(raw_hwnd) {
                            // Make an inactive tab visible and foreground before WM_CLOSE.
                            self.sync_group(app);
                        } else if win::window::is_window(hwnd) {
                            // Always ensure Office owns foreground before WM_CLOSE so its
                            // modal "Save your changes?" dialog pops up immediately instead
                            // of flashing Word's title bar.
                            if win::window::is_iconic(hwnd) {
                                win::window::show_restore(hwnd);
                            }
                            win::window::set_foreground(hwnd);
                        }
                    }
                    adopt::request_close(hwnd);
                }
            }
            FrameMsg::NewTab => {
                spawn_new_document(app);
            }
            FrameMsg::Minimize => {
                let active_doc = self
                    .model
                    .group(app)
                    .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                    .filter(|t| t.state == TabState::Attached)
                    .map(|t| HWND(t.hwnd as *mut c_void));
                if let Some(frame) = self.frames.get(&app) {
                    if let Some(doc) = active_doc.filter(|&h| win::window::is_window(h)) {
                        // Hide the strip + inactive tabs and minimize the active Office window
                        // so the pinned Word/Excel/PowerPoint taskbar & dock icon stays active.
                        frame.hide_for_minimize();
                        self.last_minimized
                            .insert(app, (doc.0 as isize, Instant::now()));
                        win::window::show_minimize(doc);
                    } else {
                        // SAFETY: live frame handle fallback when no attached doc exists.
                        let _ = unsafe { ShowWindow(frame.hwnd(), SW_MINIMIZE) };
                    }
                }
            }
            FrameMsg::ToggleMaximize => {
                if let Some(frame) = self.frames.get(&app) {
                    let frame_hwnd = frame.hwnd();
                    // SAFETY: live frame handle.
                    let cmd = if unsafe { IsZoomed(frame_hwnd).as_bool() } {
                        SW_RESTORE
                    } else {
                        SW_MAXIMIZE
                    };
                    let _ = unsafe { ShowWindow(frame_hwnd, cmd) };
                    // Return keyboard focus right back to the active Office document so the
                    // user can keep typing immediately after maximizing or restoring.
                    let active_doc = self
                        .model
                        .group(app)
                        .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                        .filter(|t| t.state == TabState::Attached)
                        .map(|t| HWND(t.hwnd as *mut c_void));
                    if let Some(doc) = active_doc {
                        if win::window::is_window(doc) {
                            win::window::set_foreground(doc);
                            win::window::place_behind(frame_hwnd, doc);
                        }
                    }
                }
            }
            FrameMsg::CloseGroup => {
                // Ask every tab in the group to close politely via WM_CLOSE in order.
                // Never forcibly destroy the frame while documents remain open (e.g. if the
                // user clicks Cancel on "Save changes?"). Once all tabs close, the group
                // empties and its frame is removed.
                let tabs: Vec<(isize, TabState)> = self
                    .model
                    .group(app)
                    .map(|g| g.tabs.iter().map(|t| (t.hwnd, t.state)).collect())
                    .unwrap_or_default();
                if tabs.is_empty() {
                    self.frames.remove(&app);
                    return;
                }
                // Give foreground back to the active Office tab first so any modal
                // "Save your changes?" dialog surfaces cleanly without title-bar flashing.
                let active_hwnd = self
                    .model
                    .group(app)
                    .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                    .filter(|t| t.state == TabState::Attached)
                    .map(|t| HWND(t.hwnd as *mut c_void));
                if let Some(active) = active_hwnd {
                    if win::window::is_window(active) {
                        if win::window::is_iconic(active) {
                            win::window::show_restore(active);
                        }
                        if !win::window::is_visible(active) {
                            win::window::show_window(active);
                        }
                        win::window::set_foreground(active);
                    }
                }
                for (raw_hwnd, state) in tabs {
                    let hwnd = HWND(raw_hwnd as *mut c_void);
                    if !win::window::is_window(hwnd) {
                        continue;
                    }
                    if state == TabState::Attached && !win::window::is_visible(hwnd) {
                        win::window::show_window(hwnd);
                    }
                    adopt::request_close(hwnd);
                }
            }
            FrameMsg::Detach(visual_index) => self.detach_tab(app, visual_index),
            FrameMsg::Reattach(visual_index) => self.reattach_tab(app, visual_index),
        }
    }

    fn detach_tab(&mut self, app: AppKind, visual_index: usize) {
        let Some(tab) = self
            .tab_at_visual_index(app, visual_index)
            .filter(|(_, t)| t.state == TabState::Attached)
            .map(|(_, t)| t.clone())
        else {
            return;
        };

        self.clear_taskbar_tracking(app, tab.hwnd);
        adopt::release(&tab, &mut self.persisted);
        self.model.detach(tab.hwnd);

        if let Some(path) = &tab.path {
            insert_detached_path(&mut self.persisted.detached_paths, path);
            if let Err(e) = state::save(&paths::state_file(), &self.persisted) {
                eprintln!("không lưu được danh sách tab đã tách ({e})");
            }
        }

        // Spec §8.1: detaching the last attached tab hides the app's tab strip.
        if self.model.attached(app).next().is_none() {
            self.frames.remove(&app);
        } else {
            self.sync_group(app);
        }
    }

    fn reattach_tab(&mut self, app: AppKind, visual_index: usize) {
        let Some((raw_hwnd, path)) = self
            .tab_at_visual_index(app, visual_index)
            .filter(|(_, t)| t.state == TabState::Detached)
            .map(|(_, t)| (t.hwnd, t.path.clone()))
        else {
            return;
        };

        let hwnd = HWND(raw_hwnd as *mut c_void);
        if !win::window::is_window(hwnd) {
            self.remove_dead_hwnd(raw_hwnd);
            return;
        }

        let monitors = win::discover::display_monitors();
        let created_new = !self.frames.contains_key(&app);
        if self.ensure_frame(app, hwnd, &monitors).is_err() {
            return;
        }
        let Some(doc_rect) = self.frames.get(&app).and_then(|f| f.document_rect()) else {
            return;
        };

        match adopt::adopt(hwnd, app, doc_rect, &mut self.persisted) {
            Ok(fresh) => {
                self.clear_taskbar_tracking(app, raw_hwnd);
                // Capture the window's latest standalone style & rect before reattaching.
                if let Some(group) = self.model.group_mut(app) {
                    if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == raw_hwnd) {
                        tab.title = clean_tab_title(&fresh.title, path.as_deref(), app);
                        tab.original = fresh.original;
                        tab.original_rect = fresh.original_rect;
                    }
                }
                self.model.reattach(raw_hwnd);
                if let Some(path) = &path {
                    if remove_detached_path(&mut self.persisted.detached_paths, path) {
                        if let Err(e) = state::save(&paths::state_file(), &self.persisted) {
                            eprintln!("không lưu được trạng thái sau khi nhập lại tab ({e})");
                        }
                    }
                }
                self.update_watched_hwnds();
                self.sync_group(app);
            }
            Err(e) => {
                eprintln!("không nhập lại được cửa sổ HWND 0x{:X} ({e})", raw_hwnd);
                if created_new && self.model.attached(app).next().is_none() {
                    self.frames.remove(&app);
                }
            }
        }
    }

    /// Updates ONLY the rendered tab labels/states on `Frame` without touching window
    /// visibility, geometry, or keyboard focus (used for title/AutoSave updates).
    pub fn refresh_strip(&self, app: AppKind) {
        let Some(frame) = self.frames.get(&app) else {
            return;
        };
        let Some(group) = self.model.group(app) else {
            return;
        };
        let all_titles = self.model.display_titles(app);
        let order = visual_order(group);
        let titles: Vec<String> = order.iter().map(|&i| all_titles[i].clone()).collect();
        let detached: Vec<bool> = order
            .iter()
            .map(|&i| group.tabs[i].state == TabState::Detached)
            .collect();
        let visual_active = group
            .active
            .and_then(|a| order.iter().position(|&idx| idx == a));
        frame.set_tabs_with_states(titles, detached, visual_active);
        frame.redraw();
    }

    /// Synchronizes an app's frame and Office windows with `Model`:
    /// projects `Attached` tabs first and `Detached` tabs dimmed at the end,
    /// shows/positions/foregrounds the active tab before hiding other `Attached` tabs,
    /// and repaints the tab strip.
    pub fn sync_group(&mut self, app: AppKind) {
        let Some(frame) = self.frames.get(&app) else {
            return;
        };
        let Some(group) = self.model.group(app) else {
            return;
        };

        let all_titles = self.model.display_titles(app);
        let order = visual_order(group);
        let titles: Vec<String> = order.iter().map(|&i| all_titles[i].clone()).collect();
        let detached: Vec<bool> = order
            .iter()
            .map(|&i| group.tabs[i].state == TabState::Detached)
            .collect();
        let visual_active = group
            .active
            .and_then(|a| order.iter().position(|&idx| idx == a));

        let active_idx = group.active;
        let active_hwnd = active_idx
            .and_then(|i| group.tabs.get(i))
            .map(|t| HWND(t.hwnd as *mut c_void));
        let all_attached: Vec<HWND> = group
            .tabs
            .iter()
            .filter(|t| t.state == TabState::Attached)
            .map(|t| HWND(t.hwnd as *mut c_void))
            .collect();

        let doc_rect = frame.document_rect();
        let frame_hwnd = frame.hwnd();
        let minimized_group = frame.is_minimized_group();

        frame.set_tabs_with_states(titles, detached, visual_active);
        frame.set_group_docs(active_hwnd, all_attached.clone());

        if minimized_group {
            return;
        }

        // Raise & foreground the active tab WITHOUT calling SW_HIDE on inactive tabs:
        // inactive tabs remain warm right behind the active tab at the same doc_rect so
        // tab switching is 0ms instant with zero Word DirectComposition surface teardown
        // and zero desktop wallpaper flash. Inactive tabs are only hidden on minimize/move/resize.
        // Assign taskbar/dock ownership to the active tab FIRST, then remove inactive tabs from
        // the taskbar so the pinned Word/Excel/PowerPoint icon stays continuously lit.
        if let (Some(doc), Some(rect)) = (active_hwnd, doc_rect) {
            let active_raw = doc.0 as isize;
            let active_known = self.taskbar_owner.get(&app) == Some(&active_raw)
                && !self.taskbar_hidden.contains(&active_raw);
            adopt::sync_taskbar_visible(doc, true, active_known);
            self.taskbar_owner.insert(app, active_raw);
            self.taskbar_hidden.remove(&active_raw);
            for &other in &all_attached {
                if other != doc {
                    let other_raw = other.0 as isize;
                    let hidden_known = self.taskbar_hidden.contains(&other_raw);
                    adopt::sync_taskbar_visible(other, false, hidden_known);
                    self.taskbar_hidden.insert(other_raw);
                    if win::window::is_iconic(other) {
                        win::window::hide_window_async(other);
                    }
                }
            }
            adopt::activate_tab(doc, rect);
            win::window::place_behind(frame_hwnd, doc);
        }
        frame.redraw();
    }

    /// Releases every adopted Office window in `app`'s group and destroys its frame.
    pub fn release_group(&mut self, app: AppKind) {
        self.persist_group_geometry(app);
        let already_released_for_slideshow =
            app == AppKind::PowerPoint && self.ppt_slideshow_suspended;
        if already_released_for_slideshow {
            self.ppt_slideshow_suspended = false;
            self.ppt_suspended_hwnds.clear();
            self.ppt_suspended_active = None;
            self.ppt_slideshow_windows.clear();
        }
        let hwnds: Vec<isize> = self
            .model
            .group(app)
            .map(|g| g.tabs.iter().map(|t| t.hwnd).collect())
            .unwrap_or_default();
        for hwnd in hwnds {
            if let Some(tab) = self.model.remove(hwnd) {
                self.last_moved_fix.remove(&hwnd);
                self.clear_taskbar_tracking(app, hwnd);
                if tab.state == TabState::Attached && !already_released_for_slideshow {
                    adopt::release(&tab, &mut self.persisted);
                }
            }
        }
        self.taskbar_owner.remove(&app);
        self.frames.remove(&app);
        self.last_minimized.remove(&app);
        self.update_watched_hwnds();
    }

    /// Releases every adopted Office window across all apps.
    pub fn release_all(&mut self) {
        for app in self.model.apps() {
            self.release_group(app);
        }
    }
}

pub(crate) fn clean_tab_title(raw_title: &str, path: Option<&str>, app: AppKind) -> String {
    if let Some(p) = path {
        if let Some(name) = Path::new(p).file_name().and_then(|s| s.to_str()) {
            let trimmed = name.trim();
            if !trimmed.is_empty() {
                return trimmed.to_string();
            }
        }
    }
    if let Some(extracted) = filter::extract_document_name(raw_title, app) {
        if !extracted.is_empty() {
            return extracted.to_string();
        }
    }
    raw_title.trim().to_string()
}

fn rects_close(a: Rect, b: Rect, tol: i32) -> bool {
    (a.left - b.left).abs() <= tol
        && (a.top - b.top).abs() <= tol
        && (a.right - b.right).abs() <= tol
        && (a.bottom - b.bottom).abs() <= tol
}

pub(crate) fn visual_order(group: &Group) -> Vec<usize> {
    let mut order = Vec::with_capacity(group.tabs.len());
    for (i, t) in group.tabs.iter().enumerate() {
        if t.state == TabState::Attached {
            order.push(i);
        }
    }
    for (i, t) in group.tabs.iter().enumerate() {
        if t.state == TabState::Detached {
            order.push(i);
        }
    }
    order
}

fn contains_detached_path(set: &BTreeSet<String>, path: &str) -> bool {
    let key = path.to_lowercase();
    set.iter().any(|p| p.to_lowercase() == key)
}

fn insert_detached_path(set: &mut BTreeSet<String>, path: &str) {
    if !contains_detached_path(set, path) {
        set.insert(path.to_string());
    }
}

fn remove_detached_path(set: &mut BTreeSet<String>, path: &str) -> bool {
    let key = path.to_lowercase();
    let before = set.len();
    set.retain(|p| p.to_lowercase() != key);
    set.len() != before
}

pub(crate) fn new_tab_command(app: AppKind) -> (&'static str, Option<&'static str>) {
    match app {
        AppKind::Word => ("winword.exe", Some("/w")),
        AppKind::Excel => ("excel.exe", None),
        AppKind::PowerPoint => ("powerpnt.exe", None),
    }
}

pub(crate) fn office_com_new_doc_spec(app: AppKind) -> (&'static str, &'static str) {
    match app {
        AppKind::Word => ("Word.Application", "Documents"),
        AppKind::Excel => ("Excel.Application", "Workbooks"),
        AppKind::PowerPoint => ("PowerPoint.Application", "Presentations"),
    }
}

/// HRESULTs returned by Office Automation when a modal dialog or in-cell editor is active.
/// In those states we should not spawn a duplicate Office process via `ShellExecuteW`.
pub(crate) fn is_office_busy_hresult(code: i32) -> bool {
    const RPC_E_CALL_REJECTED: i32 = 0x8001_0001_u32 as i32;
    const RPC_E_SERVERCALL_RETRYLATER: i32 = 0x8001_010A_u32 as i32;
    const VBA_E_IGNORE: i32 = 0x800A_C472_u32 as i32;
    matches!(
        code,
        RPC_E_CALL_REJECTED | RPC_E_SERVERCALL_RETRYLATER | VBA_E_IGNORE
    )
}

const LOCALE_USER_DEFAULT: u32 = 0x0400;

unsafe fn com_get_dispid(disp: &IDispatch, name: &str) -> Result<i32, i32> {
    let mut wide: Vec<u16> = name.encode_utf16().chain(std::iter::once(0)).collect();
    let name_ptr = PCWSTR(wide.as_mut_ptr());
    let mut dispid = 0i32;
    disp.GetIDsOfNames(
        &GUID::zeroed(),
        &name_ptr as *const PCWSTR,
        1,
        LOCALE_USER_DEFAULT,
        &mut dispid,
    )
    .map_err(|e| e.code().0)?;
    Ok(dispid)
}

/// Asks the running Office instance (via ROT `GetActiveObject`) to create a fresh blank
/// document/workbook/presentation inside the existing process (`Documents.Add`, `Workbooks.Add`,
/// `Presentations.Add`), releasing every COM reference immediately before returning.
fn try_com_new_document(app: AppKind) -> Result<(), i32> {
    // SAFETY: short-lived STA COM init on a dedicated helper thread, paired with CoUninitialize.
    let co_init_ok = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) }.is_ok();
    let result = (|| -> Result<(), i32> {
        let (prog_id, collection_prop) = office_com_new_doc_spec(app);
        let prog_w: Vec<u16> = prog_id.encode_utf16().chain(std::iter::once(0)).collect();
        // SAFETY: valid null-terminated ProgID; all COM interfaces are dropped before CoUninitialize.
        unsafe {
            let clsid = CLSIDFromProgID(PCWSTR(prog_w.as_ptr())).map_err(|e| e.code().0)?;
            let mut unk: Option<IUnknown> = None;
            GetActiveObject(&clsid, None, &mut unk).map_err(|e| e.code().0)?;
            let app_disp: IDispatch = unk.ok_or(-1)?.cast().map_err(|e| e.code().0)?;

            let prop_dispid = com_get_dispid(&app_disp, collection_prop)?;
            let mut params = DISPPARAMS::default();
            let mut col_var = VARIANT::default();
            let get_res = app_disp.Invoke(
                prop_dispid,
                &GUID::zeroed(),
                LOCALE_USER_DEFAULT,
                DISPATCH_PROPERTYGET,
                &mut params,
                Some(&mut col_var),
                None,
                None,
            );
            let col_disp = if get_res.is_ok() {
                let inner = &col_var.Anonymous.Anonymous;
                if inner.vt == VT_DISPATCH {
                    inner.Anonymous.pdispVal.as_ref().cloned()
                } else {
                    None
                }
            } else {
                None
            };
            let _ = VariantClear(&mut col_var);
            get_res.map_err(|e| e.code().0)?;
            let col_disp = col_disp.ok_or(-1)?;

            let add_dispid = com_get_dispid(&col_disp, "Add")?;
            let mut add_params = DISPPARAMS::default();
            let mut add_res = VARIANT::default();
            let invoke_res = col_disp.Invoke(
                add_dispid,
                &GUID::zeroed(),
                LOCALE_USER_DEFAULT,
                DISPATCH_METHOD,
                &mut add_params,
                Some(&mut add_res),
                None,
                None,
            );
            let _ = VariantClear(&mut add_res);
            invoke_res.map_err(|e| e.code().0)?;
            Ok(())
        }
    })();
    if co_init_ok {
        // SAFETY: all COM objects above have been dropped before uninitializing this thread's STA.
        unsafe { CoUninitialize() };
    }
    result
}

fn spawn_new_document(app: AppKind) {
    let spawned = std::thread::Builder::new()
        .name("offtab-new-tab".into())
        .spawn(move || match try_com_new_document(app) {
            Ok(()) => {}
            Err(code) if is_office_busy_hresult(code) => {}
            Err(_) => shell_execute_new_document(app),
        });
    if spawned.is_err() {
        shell_execute_new_document(app);
    }
}

fn shell_execute_new_document(app: AppKind) {
    let (exe, args) = new_tab_command(app);
    let exe_w: Vec<u16> = exe.encode_utf16().chain(std::iter::once(0)).collect();
    let args_w: Option<Vec<u16>> =
        args.map(|a| a.encode_utf16().chain(std::iter::once(0)).collect());
    let params = args_w
        .as_ref()
        .map(|v| PCWSTR(v.as_ptr()))
        .unwrap_or(PCWSTR::null());

    // SAFETY: valid null-terminated wide strings; ShellExecuteW launches the Office app.
    let res = unsafe {
        ShellExecuteW(
            None,
            w!("open"),
            PCWSTR(exe_w.as_ptr()),
            params,
            PCWSTR::null(),
            SW_SHOWNORMAL,
        )
    };
    if (res.0 as usize) <= 32 {
        eprintln!(
            "không mở được tài liệu mới cho {} (ShellExecuteW={})",
            app.display_name(),
            res.0 as usize
        );
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use offtab_core::layout::Rect;
    use offtab_core::model::Tab;
    use offtab_core::style::WindowStyles;

    #[test]
    fn new_tab_command_matches_each_office_app() {
        assert_eq!(new_tab_command(AppKind::Word), ("winword.exe", Some("/w")));
        assert_eq!(new_tab_command(AppKind::Excel), ("excel.exe", None));
        assert_eq!(new_tab_command(AppKind::PowerPoint), ("powerpnt.exe", None));
    }

    #[test]
    fn office_com_new_doc_spec_and_busy_hresults_match_all_three_apps() {
        assert_eq!(
            office_com_new_doc_spec(AppKind::Word),
            ("Word.Application", "Documents")
        );
        assert_eq!(
            office_com_new_doc_spec(AppKind::Excel),
            ("Excel.Application", "Workbooks")
        );
        assert_eq!(
            office_com_new_doc_spec(AppKind::PowerPoint),
            ("PowerPoint.Application", "Presentations")
        );
        assert!(is_office_busy_hresult(0x8001_0001_u32 as i32));
        assert!(is_office_busy_hresult(0x8001_010A_u32 as i32));
        assert!(is_office_busy_hresult(0x800A_C472_u32 as i32));
        assert!(!is_office_busy_hresult(0x8004_01E3_u32 as i32)); // MK_E_UNAVAILABLE
    }

    #[test]
    fn close_tab_does_not_remove_tab_from_model_immediately() {
        let mut app = App::new(true, PersistedState::default());
        app.model.add(
            AppKind::Word,
            Tab {
                hwnd: 123_456_789, // odd fake handle, never a valid HWND
                title: "Doc1.docx - Word".into(),
                path: None,
                original: WindowStyles::default(),
                original_rect: Rect::default(),
                state: TabState::Attached,
            },
        );
        app.handle(AppKind::Word, FrameMsg::CloseTab(0));
        // Tab must remain until EVENT_OBJECT_DESTROY confirms Office actually closed it.
        assert_eq!(app.model.group(AppKind::Word).unwrap().tabs.len(), 1);
    }

    #[test]
    fn select_tab_updates_active_tab_in_model() {
        let mut app = App::new(true, PersistedState::default());
        for (hwnd, title) in [(101, "A.docx - Word"), (103, "B.docx - Word")] {
            app.model.add(
                AppKind::Word,
                Tab {
                    hwnd,
                    title: title.into(),
                    path: None,
                    original: WindowStyles::default(),
                    original_rect: Rect::default(),
                    state: TabState::Attached,
                },
            );
        }
        assert_eq!(app.model.group(AppKind::Word).unwrap().active, Some(0));
        app.handle(AppKind::Word, FrameMsg::SelectTab(1));
        assert_eq!(app.model.group(AppKind::Word).unwrap().active, Some(1));
    }

    #[test]
    fn close_group_does_not_drop_tabs_until_windows_actually_close_and_prune_clears_dead() {
        let mut app = App::new(true, PersistedState::default());
        app.model.add(
            AppKind::Word,
            Tab {
                hwnd: 123_456_789, // odd fake handle -> IsWindow is false
                title: "Dirty.docx - Word".into(),
                path: None,
                original: WindowStyles::default(),
                original_rect: Rect::default(),
                state: TabState::Attached,
            },
        );
        app.handle(AppKind::Word, FrameMsg::CloseGroup);
        // CloseGroup only posts WM_CLOSE; it does not immediately strip the model.
        assert_eq!(app.model.group(AppKind::Word).unwrap().tabs.len(), 1);
        // Once the window is gone (!IsWindow), prune_closed_tabs drops the tab and group.
        app.prune_closed_tabs();
        assert!(app.model.group(AppKind::Word).is_none());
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
        app.model.add(
            AppKind::Word,
            Tab {
                hwnd: 123_456_789,
                title: "Gone.docx - Word".into(),
                path: None,
                original: WindowStyles::default(),
                original_rect: Rect::default(),
                state: TabState::Attached,
            },
        );
        app.handle_watch_event(WatchEvent::Destroyed(HWND(123_456_789 as *mut c_void)));
        assert!(app.model.group(AppKind::Word).is_none());
        assert!(app.persisted.orphans.is_empty());
    }

    #[test]
    fn appeared_event_does_not_duplicate_existing_tab() {
        let mut app = App::new(true, PersistedState::default());
        app.model.add(
            AppKind::Word,
            Tab {
                hwnd: 123_456_789,
                title: "Existing.docx - Word".into(),
                path: None,
                original: WindowStyles::default(),
                original_rect: Rect::default(),
                state: TabState::Attached,
            },
        );
        app.handle_watch_event(WatchEvent::Appeared(HWND(123_456_789 as *mut c_void)));
        assert_eq!(app.model.group(AppKind::Word).unwrap().tabs.len(), 1);
    }

    #[test]
    fn visual_order_places_detached_tabs_at_the_end_and_maps_active() {
        let mut app = App::new(true, PersistedState::default());
        for (hwnd, title) in [
            (101, "A.docx - Word"),
            (103, "B.docx - Word"),
            (105, "C.docx - Word"),
        ] {
            app.model.add(
                AppKind::Word,
                Tab {
                    hwnd,
                    title: title.into(),
                    path: None,
                    original: WindowStyles::default(),
                    original_rect: Rect::default(),
                    state: TabState::Attached,
                },
            );
        }
        assert!(app.model.detach(103));
        assert!(app.model.activate(105));
        let group = app.model.group(AppKind::Word).unwrap();
        let order = visual_order(group);
        // Visual order: [A(0), C(2), B(1)] — detached tab B sits at the end.
        assert_eq!(order, vec![0, 2, 1]);
        assert_eq!(
            app.tab_at_visual_index(AppKind::Word, 2).unwrap().1.hwnd,
            103
        );
        let visual_active = group
            .active
            .and_then(|a| order.iter().position(|&idx| idx == a));
        assert_eq!(visual_active, Some(1));
    }

    #[test]
    fn detached_paths_helpers_are_case_insensitive() {
        let mut set = BTreeSet::new();
        insert_detached_path(&mut set, r"C:\Sandbox\OFFTAB_SANDBOX_1.docx");
        insert_detached_path(&mut set, r"c:\sandbox\offtab_sandbox_1.docx");
        assert_eq!(set.len(), 1);
        assert!(contains_detached_path(
            &set,
            r"c:\sandbox\OFFTAB_SANDBOX_1.DOCX"
        ));
        assert!(remove_detached_path(
            &mut set,
            r"C:\SANDBOX\offtab_sandbox_1.docx"
        ));
        assert!(set.is_empty());
    }

    #[test]
    fn detached_remembered_tab_is_not_added_to_orphans() {
        let mut app = App::new(true, PersistedState::default());
        app.add_detached_window(
            AppKind::Word,
            HWND(123_456_789 as *mut c_void),
            Some(r"C:\Sandbox\OFFTAB_SANDBOX_1.docx".into()),
        );
        let tab = app.model.tab(123_456_789).unwrap();
        assert_eq!(tab.state, TabState::Detached);
        assert!(app.persisted.orphans.is_empty());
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
        for (kind, hwnd, title) in [
            (AppKind::Word, 101, "W1.docx - Word"),
            (AppKind::Word, 103, "W2.docx - Word"),
            (AppKind::Excel, 201, "E1.xlsx - Excel"),
            (AppKind::Excel, 203, "E2.xlsx - Excel"),
            (AppKind::PowerPoint, 301, "P1.pptx - PowerPoint"),
        ] {
            app.model.add(
                kind,
                Tab {
                    hwnd,
                    title: title.into(),
                    path: None,
                    original: WindowStyles::default(),
                    original_rect: Rect::default(),
                    state: TabState::Attached,
                },
            );
        }

        // Switching and detaching in Word must not disturb Excel or PowerPoint.
        app.handle(AppKind::Word, FrameMsg::SelectTab(1));
        assert_eq!(app.model.group(AppKind::Word).unwrap().active, Some(1));
        assert_eq!(app.model.group(AppKind::Excel).unwrap().active, Some(0));
        assert_eq!(
            app.model.group(AppKind::PowerPoint).unwrap().active,
            Some(0)
        );
        assert_eq!(
            app.model.apps(),
            vec![AppKind::Word, AppKind::Excel, AppKind::PowerPoint]
        );
    }

    #[test]
    fn ppt_slideshow_suspend_and_resume_preserves_other_apps() {
        let mut app = App::new(true, PersistedState::default());
        for (kind, hwnd, title) in [
            (AppKind::Word, 101, "W1.docx - Word"),
            (AppKind::Excel, 201, "E1.xlsx - Excel"),
            (AppKind::PowerPoint, 301, "P1.pptx - PowerPoint"),
        ] {
            app.model.add(
                kind,
                Tab {
                    hwnd,
                    title: title.into(),
                    path: None,
                    original: WindowStyles::default(),
                    original_rect: Rect::default(),
                    state: TabState::Attached,
                },
            );
        }

        app.suspend_powerpoint_for_slideshow();
        assert!(app.ppt_slideshow_suspended);
        assert_eq!(app.ppt_suspended_hwnds, vec![301]);
        assert_eq!(app.ppt_suspended_active, Some(301));
        // Word and Excel groups stay completely untouched.
        assert_eq!(app.model.group(AppKind::Word).unwrap().active, Some(0));
        assert_eq!(app.model.group(AppKind::Excel).unwrap().active, Some(0));

        app.resume_powerpoint_after_slideshow();
        assert!(!app.ppt_slideshow_suspended);
        assert!(app.ppt_suspended_hwnds.is_empty());
        assert_eq!(app.model.group(AppKind::Word).unwrap().active, Some(0));
        assert_eq!(app.model.group(AppKind::Excel).unwrap().active, Some(0));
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
    fn ipc_title_changed_updates_tab_title_and_path() {
        let mut app = App::new(false, PersistedState::default());
        app.model.add(
            AppKind::Word,
            Tab {
                hwnd: 123_456_789,
                title: "Document1 - Word".into(),
                path: None,
                original: WindowStyles::default(),
                original_rect: Rect::default(),
                state: TabState::Attached,
            },
        );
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
        app.model.add(
            AppKind::Word,
            Tab {
                hwnd: 1001,
                title: "CV_giam_gia_Dong_Da".into(),
                path: None,
                original: WindowStyles::default(),
                original_rect: Rect::default(),
                state: TabState::Attached,
            },
        );
        app.model.add(
            AppKind::Word,
            Tab {
                hwnd: 1002,
                title: "SPIKE_A".into(),
                path: None,
                original: WindowStyles::default(),
                original_rect: Rect::default(),
                state: TabState::Attached,
            },
        );
        app.model.activate(1002);

        // Word closes SPIKE_A and renames the recycled OpusApp window to bare "Word".
        app.handle_ipc_event(IpcEvent::Client(ClientMsg::WindowTitleChanged {
            hwnd: 1002,
            title: "Word".into(),
            path: None,
        }));

        assert!(app.model.tab(1002).is_none());
        let g = app.model.group(AppKind::Word).unwrap();
        assert_eq!(g.tabs.len(), 1);
        assert_eq!(g.active, Some(0));
        assert_eq!(g.tabs[0].hwnd, 1001);
    }
}
