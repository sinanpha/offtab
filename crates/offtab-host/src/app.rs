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
use windows::Win32::Foundation::HWND;
use windows::Win32::UI::WindowsAndMessaging::{
    IsZoomed, ShowWindow, SW_MAXIMIZE, SW_MINIMIZE, SW_RESTORE, WS_MAXIMIZE,
};

use crate::adopt;
use crate::cloak;
use crate::frame::{Frame, FrameMsg};
use crate::ipc::IpcEvent;
use crate::office_com;
use crate::paths;
use crate::preview::TabPreview;
use crate::watch::WatchEvent;
use crate::win;

/// Win32 window class created by PowerPoint when running a full-screen Slide Show.
pub(crate) const PPT_SLIDESHOW_CLASS: &str = "screenClass";

pub(crate) fn is_ppt_slideshow_class(class: &str) -> bool {
    class == PPT_SLIDESHOW_CLASS
}

/// Tracks a recent minimize event per app so transient foreground bounces onto `Frame` or
/// background tabs do not undo an in-flight minimize.
#[derive(Clone, Copy, Debug)]
struct MinimizeGuard {
    hwnd: isize,
    at: Instant,
    host_initiated: bool,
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
    /// The active document the user is dragging / resizing by its own title bar or edges (seen
    /// in its move / size loop), until its `MoveSizeEnd` is handled.
    doc_dragging: Option<isize>,
    /// A detached window being dragged over the strip, which the strip was raised above so
    /// its drop indicator shows; put back below its document if the drop goes elsewhere.
    strip_raised_for: Option<isize>,
    /// Last time the group was fitted to a Snap zone of a document: (doc, zone, when).
    last_zone_fill: Option<(isize, Rect, Instant)>,
    last_minimized: BTreeMap<AppKind, MinimizeGuard>,
    taskbar_owner: BTreeMap<AppKind, isize>,
    taskbar_hidden: BTreeSet<isize>,
    path_resolver: office_com::PathResolver,
    excel_closer: office_com::ExcelCloser,
    saved_checker: office_com::SavedChecker,
    /// Visible Office windows still titled with a bare app name (e.g. PowerPoint's Start
    /// screen). Re-checked on a fast timer because PowerPoint renames them into documents
    /// without raising `EVENT_OBJECT_NAMECHANGE`.
    pending_bare: BTreeSet<isize>,
    /// Parked bare-title windows cloaked on arrival (a new document of an open group, still
    /// titled just "Excel"/"Word"), with the cloak time so the first-paint wait counts from it.
    precloaked_at: BTreeMap<isize, Instant>,
    /// Frames to keep glued right behind a document that just became foreground. Office
    /// raises its window to the top ~200ms AFTER `EVENT_SYSTEM_FOREGROUND` is delivered, so a
    /// single `place_behind` at event time can leave the strip buried under another app's
    /// frame (another group's tab strip then shows on top of this document).
    zfix: Vec<(AppKind, isize, Instant)>,
    /// Newly opened documents kept DWM-cloaked while they paint for the first time, with the
    /// active tab they will replace. Excel shows a brand-new workbook window immediately and
    /// paints it in stages (white, grey body, grid, Ribbon) for ~200ms; revealing it only once
    /// painted turns "+" / File > Open into one instant switch instead of a visible build-up.
    reveal: Vec<PendingReveal>,
}

struct PendingReveal {
    app: AppKind,
    hwnd: isize,
    /// Active tab when the new window appeared; if the user switches elsewhere meanwhile, the
    /// new tab simply stays an ordinary (concealed) inactive tab.
    prev_active: isize,
    since: Instant,
}

/// Minimum time a new document stays cloaked so its first paint (Ribbon included) completes.
const REVEAL_MIN: Duration = Duration::from_millis(260);

/// How long after a foreground change the strip keeps being re-glued to its document.
const ZFIX_WINDOW: Duration = Duration::from_millis(600);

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
            doc_dragging: None,
            strip_raised_for: None,
            last_zone_fill: None,
            last_minimized: BTreeMap::new(),
            taskbar_owner: BTreeMap::new(),
            taskbar_hidden: BTreeSet::new(),
            path_resolver: office_com::PathResolver::new(),
            excel_closer: office_com::ExcelCloser::new(),
            saved_checker: office_com::SavedChecker::new(),
            pending_bare: BTreeSet::new(),
            precloaked_at: BTreeMap::new(),
            zfix: Vec::new(),
            reveal: Vec::new(),
        }
    }

    /// Conceals an inactive attached tab. Excel and Word tabs are DWM-cloaked through the
    /// add-in sink (instant, flash-free switching, and a new document waiting for its reveal
    /// stays cloaked instead of being hidden and repainted); PowerPoint, or any app without a
    /// sink, falls back to `adopt::hide_inactive_tab`.
    fn conceal_inactive_tab(
        taskbar_hidden: &mut BTreeSet<isize>,
        app: AppKind,
        other: HWND,
        active: HWND,
        doc_rect: Option<Rect>,
    ) {
        let other_raw = other.0 as isize;
        let cloaked = matches!(app, AppKind::Excel | AppKind::Word)
            && doc_rect.is_some_and(|dr| adopt::cloak_inactive_tab(other, active, dr));
        if !cloaked {
            let hidden_known = taskbar_hidden.contains(&other_raw);
            adopt::hide_inactive_tab(other, hidden_known);
        }
        taskbar_hidden.insert(other_raw);
    }

    fn clear_taskbar_tracking(&mut self, app: AppKind, raw: isize) {
        self.taskbar_hidden.remove(&raw);
        if self.taskbar_owner.get(&app) == Some(&raw) {
            self.taskbar_owner.remove(&app);
        }
    }

    /// Chrome-style minimize for a tabbed group: hides `Frame` and inactive attached tabs
    /// (which already have `WS_EX_TOOLWINDOW` and no taskbar preview), arms the 350ms
    /// host-initiated bounce guard, and minimizes ONLY `active_doc` (`SC_MINIMIZE`) so
    /// 1 single preview remains lit on the taskbar/dock while detached windows stay untouched.
    fn minimize_group_chrome(
        &mut self,
        app: AppKind,
        active_doc: HWND,
        also_minimize_active: bool,
    ) {
        self.last_minimized.insert(
            app,
            MinimizeGuard {
                hwnd: active_doc.0 as isize,
                at: Instant::now(),
                host_initiated: true,
            },
        );
        if let Some(frame) = self.frames.get(&app) {
            frame.hide_for_minimize();
        }
        let inactive: Vec<HWND> = self
            .model
            .attached(app)
            .map(|t| HWND(t.hwnd as *mut c_void))
            .filter(|&h| h != active_doc)
            .collect();
        for other in inactive {
            // Cloaked tabs are already invisible and off the taskbar: keep them rendered.
            if win::window::is_window(other)
                && win::window::is_visible(other)
                && !cloak::is_cloaked(other)
            {
                win::window::hide_window_async(other);
            }
        }
        if also_minimize_active
            && win::window::is_window(active_doc)
            && !win::window::is_iconic(active_doc)
        {
            win::window::show_minimize(active_doc);
        }
    }

    /// Returns `true` when `on_foreground` should ignore a transient focus bounce caused by a
    /// recent minimize. Host-initiated minimizes (`—` button) suppress bounces for 350ms even
    /// before `IsIconic(hwnd)` flips to `true`, covering the async `PostMessageW(SC_MINIMIZE)`
    /// delivery window; `on_restored` clears the guard immediately if the user restores early.
    fn is_minimize_suppressed(&self, app: AppKind) -> bool {
        let Some(&guard) = self.last_minimized.get(&app) else {
            return false;
        };
        let elapsed = guard.at.elapsed();
        if guard.host_initiated && elapsed < Duration::from_millis(350) {
            return true;
        }
        elapsed < Duration::from_millis(600)
            && win::window::is_iconic(HWND(guard.hwnd as *mut c_void))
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
                let register_tb = adopted_in_app == 0 && self.taskbar_owner.get(&app).is_none();
                match adopt::adopt(hwnd, app, doc_rect, register_tb, &mut self.persisted) {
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
                if !self.sandbox_only {
                    self.path_resolver.request(app, self.com_hints(app));
                }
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
        crate::trace::log(format_args!("watch {ev:?}"));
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

        // An open group with a visible active tab: keep showing that tab while the new window
        // paints its first frame behind a DWM cloak (see `reveal`).
        let prev_active = self.reveal_candidate_prev(app);
        let cloaked_since = self.precloaked_at.remove(&raw);
        let pre_cloaked =
            prev_active.is_some() && (cloaked_since.is_some() || cloak::request(hwnd, true));

        let register_tb = self.taskbar_owner.get(&app).is_none();
        match adopt::adopt(hwnd, app, doc_rect, register_tb, &mut self.persisted) {
            Ok(mut tab) => {
                self.clear_taskbar_tracking(app, raw);
                tab.title = clean_tab_title(&tab.title, matched_path.as_deref(), app);
                tab.path = matched_path;
                // The add-in only cloaks adopted (marked) windows: retry now that it is.
                let cloaked = prev_active.is_some() && (pre_cloaked || cloak::request(hwnd, true));
                if let (true, Some(prev)) = (cloaked, prev_active) {
                    self.model.add(app, tab);
                    self.update_watched_hwnds();
                    self.refresh_strip(app);
                    self.reveal.retain(|r| r.app != app);
                    self.reveal.push(PendingReveal {
                        app,
                        hwnd: raw,
                        prev_active: prev,
                        since: cloaked_since.unwrap_or_else(Instant::now),
                    });
                    if !self.sandbox_only && self.model.tab(raw).is_some_and(|t| t.path.is_none()) {
                        self.path_resolver.request(app, self.com_hints(app));
                    }
                    return;
                }
                self.model.add(app, tab);
                // Spec §7.2: newly opened document becomes the active tab.
                self.model.activate(raw);
                self.update_watched_hwnds();
                self.sync_group(app);
                if !self.sandbox_only && self.model.tab(raw).is_some_and(|t| t.path.is_none()) {
                    self.path_resolver.request(app, self.com_hints(app));
                }
            }
            Err(e) => {
                eprintln!("không nhận được cửa sổ mới HWND 0x{:X} ({e})", raw);
                if pre_cloaked || cloaked_since.is_some() {
                    cloak::uncloak_if_cloaked(hwnd);
                }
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
        // Show the next tab FIRST: restoring the recycled window's styles and saving
        // state.json below waits on Office (busy closing), and until the next tab is up the
        // app behind shows through the hollow frame (~100ms when closing a Word tab).
        let group_left =
            self.model.group(app).is_some() && self.model.attached(app).next().is_some();
        if group_left {
            self.sync_group(app);
        }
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
        if !group_left {
            self.persist_group_geometry(app);
            self.frames.remove(&app);
            self.last_minimized.remove(&app);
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
            if self.is_minimize_suppressed(app) {
                frame.hide_for_minimize();
                return;
            }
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
                            self.last_minimized.insert(
                                app,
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
        if let Some((app, owner_hwnd)) = self.find_managed_owner(hwnd) {
            if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
                return;
            }
            // Office focuses a new document the moment it shows it; it stays cloaked until
            // painted, so keep the current tab on screen instead of switching early.
            if self.reveal.iter().any(|r| r.hwnd == owner_hwnd.0 as isize) {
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
                    // Active tab just minimized externally (e.g. Win+Down or clicked dock icon)
                    // and Windows bounced focus to an inactive visible tab behind it. Hide the
                    // strip and inactive tabs instead of switching away from the minimized tab.
                    self.minimize_group_chrome(app, prev, false);
                    return;
                }
            }
            if self.is_minimize_suppressed(app) {
                // Stale focus event (either while an async SC_MINIMIZE is in flight or a
                // fallback bounce onto an inactive tab behind it). Keep the minimize intact.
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
            self.zfix.retain(|&(a, _, _)| a != app);
            self.zfix.push((app, owner_hwnd.0 as isize, Instant::now()));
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
                // Re-hide any inactive attached tabs that were temporarily revealed (e.g., a
                // sibling shown before closing a tab, when the user clicked Cancel on "Save?").
                // Not while the foreground is a dialog of this document (the "Save?" prompt
                // itself): that sibling must stay ready underneath for when the tab goes away.
                let owner_itself = hwnd == owner_hwnd;
                let visible_inactive: Vec<isize> = self
                    .model
                    .attached(app)
                    .map(|t| t.hwnd)
                    .filter(|&raw| {
                        let h = HWND(raw as *mut c_void);
                        owner_itself
                            && raw != owner_hwnd.0 as isize
                            && win::window::is_visible(h)
                            && !cloak::is_cloaked(h)
                    })
                    .collect();
                let doc_rect = self.frames.get(&app).and_then(|f| f.document_rect());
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
        let already_minimizing = self.last_minimized.get(&app).is_some_and(|g| {
            g.hwnd == raw && g.host_initiated && g.at.elapsed() < Duration::from_millis(500)
        });
        if already_minimizing {
            if let Some(frame) = self.frames.get(&app) {
                frame.hide_for_minimize();
            }
            return;
        }
        if self.frames.contains_key(&app) {
            self.minimize_group_chrome(app, hwnd, false);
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
        // Live Chrome-style drag-to-reattach indicator when dragging a detached window
        // over an unobstructed OffTab tab strip of the same Office app.
        if self
            .model
            .tab(raw)
            .is_some_and(|t| t.state == TabState::Detached)
        {
            if let Some(frame) = self.frames.get(&app) {
                let slot = if win::window::is_lbutton_down() && !frame.is_minimized_group() {
                    win::window::cursor_pos().and_then(|(cx, cy)| {
                        let s = frame.strip_drop_slot(cx, cy)?;
                        if win::window::is_drop_target_visible_under(
                            hwnd,
                            frame.hwnd(),
                            frame.active_doc(),
                            cx,
                            cy,
                        ) {
                            Some(s)
                        } else {
                            None
                        }
                    })
                } else {
                    None
                };
                frame.set_drop_indicator(slot);
                // Like Chrome: while a window hovers the strip, the strip (a hollow frame, so
                // only the strip itself) comes above that window so the drop slot is visible.
                // Office raises the window it moves on every step, so raise again each time.
                if slot.is_some() {
                    win::window::place_above(frame.hwnd(), hwnd);
                    self.strip_raised_for = Some(raw);
                }
            }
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
        if win::window::is_zoomed(hwnd) && !win::window::is_iconic(frame.hwnd()) {
            // Office's own maximize button, a double-click on its title bar or Win+Up
            // maximized the document itself (it would cover the strip): undo that and
            // maximize / restore the whole group instead, exactly like the strip's button.
            crate::trace::log(format_args!(
                "doc 0x{raw:x} maximized by Office -> group toggle"
            ));
            win::window::show_normal(hwnd);
            self.last_moved_fix.remove(&raw);
            self.handle(app, FrameMsg::ToggleMaximize);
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
        if self.follow_user_moved_doc(app, hwnd, actual) {
            return;
        }
        let now = Instant::now();
        if let Some((prev_rect, prev_at)) = self.last_moved_fix.get(&raw) {
            if *prev_rect == expected && now.duration_since(*prev_at) < Duration::from_millis(250) {
                return;
            }
        }
        self.last_moved_fix.insert(raw, (expected, now));
        win::window::set_rect_async(hwnd, win::window::doc_window_rect(hwnd, expected));
    }

    /// The user (by the document's own title bar or edges) or Windows Snap moved the active
    /// document to `actual` (its visible bounds): move the group with it instead of snapping it
    /// back. Returns `false` when this is neither, so the caller puts the document back below
    /// the strip.
    fn follow_user_moved_doc(&mut self, app: AppKind, hwnd: HWND, actual: Rect) -> bool {
        let raw = hwnd.0 as isize;
        let arranged = win::window::is_arranged(hwnd);
        let in_loop = win::window::is_in_move_size(hwnd);
        if in_loop {
            self.doc_dragging = Some(raw);
        }
        let Some(frame) = self.frames.get(&app) else {
            return false;
        };
        if in_loop || (self.doc_dragging == Some(raw) && !arranged) {
            // Dragging or resizing the document: the strip rides right above it. Even a
            // snapped document resized along its shared edge stays put, strip included.
            frame.move_group_to(frame.group_rect_around_document(actual), true);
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

    fn on_move_size_end(&mut self, hwnd: HWND) {
        let raw = hwnd.0 as isize;
        let Some(app) = self.model.app_of(raw) else {
            return;
        };
        if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
            return;
        }
        if self.doc_dragging == Some(raw) {
            // The user let go of the document: settle the group on its final rect (or on the
            // Snap zone it was dropped into) and re-fit the cloaked tabs.
            self.doc_dragging = None;
            if let (Some(frame), Some(actual)) =
                (self.frames.get(&app), win::window::visible_rect(hwnd))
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
            return;
        }
        if !self
            .model
            .tab(raw)
            .is_some_and(|t| t.state == TabState::Detached)
        {
            return;
        }
        let drop_slot = if let Some(frame) = self.frames.get(&app) {
            frame.set_drop_indicator(None);
            if frame.is_minimized_group() {
                None
            } else {
                win::window::cursor_pos().and_then(|(cx, cy)| {
                    let slot = frame.strip_drop_slot(cx, cy)?;
                    if win::window::is_drop_target_visible_under(
                        hwnd,
                        frame.hwnd(),
                        frame.active_doc(),
                        cx,
                        cy,
                    ) {
                        Some(slot)
                    } else {
                        None
                    }
                })
            }
        } else {
            None
        };
        let raised = self.strip_raised_for.take() == Some(raw);
        if let Some(slot) = drop_slot {
            self.reattach_tab_by_hwnd(app, raw, Some(slot));
        } else if raised {
            // Dropped elsewhere: the strip goes back below its own document again.
            if let Some(frame) = self.frames.get(&app) {
                if let Some(doc) = frame.active_doc() {
                    win::window::place_behind(frame.hwnd(), doc);
                }
            }
        }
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
            self.clear_taskbar_tracking(AppKind::PowerPoint, tab.hwnd);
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

        for (idx, hwnd) in live.into_iter().enumerate() {
            let raw = hwnd.0 as isize;
            let register_tb = idx == 0 && self.taskbar_owner.get(&AppKind::PowerPoint).is_none();
            if let Ok(fresh) = adopt::adopt(
                hwnd,
                AppKind::PowerPoint,
                doc_rect,
                register_tb,
                &mut self.persisted,
            ) {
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
                    if filter::is_pending_bare_window(&win::discover::window_facts(hwnd)) {
                        self.park_bare(app, raw);
                    }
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

                let register_tb = self.taskbar_owner.get(&app).is_none();
                match adopt::adopt(hwnd, app, doc_rect, register_tb, &mut self.persisted) {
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
            IpcEvent::Client(ClientMsg::CycleTab { hwnd: raw, forward }) => {
                self.cycle_tab(raw, forward);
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

    /// Drains async COM `FullName` lookups, enriching tracked tabs with real file paths
    /// (enabling `:2` numbering, full-path tooltips, and remembered detached tabs even for
    /// documents opened after Office startup or renamed via `Save As`).
    pub fn poll_resolved_paths(&mut self) {
        for (app, raw_hwnd, saved) in self.saved_checker.drain() {
            self.on_saved_state(app, raw_hwnd, saved);
        }
        for (app, windows) in self.path_resolver.drain() {
            let mut strip_changed = false;
            let mut to_auto_detach = Vec::new();
            for w in windows {
                if self.model.app_of(w.hwnd) != Some(app) {
                    continue;
                }
                let mut tab_attached = false;
                if let Some(group) = self.model.group_mut(app) {
                    if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == w.hwnd) {
                        tab_attached = tab.state == TabState::Attached;
                        if w.path.is_some() && tab.path != w.path {
                            tab.path = w.path.clone();
                            strip_changed = true;
                        }
                        let cleaned = clean_tab_title(&w.title, tab.path.as_deref(), app);
                        if !cleaned.is_empty() && tab.title != cleaned {
                            tab.title = cleaned;
                            strip_changed = true;
                        }
                    }
                }
                if tab_attached
                    && w.path
                        .as_deref()
                        .is_some_and(|p| contains_detached_path(&self.persisted.detached_paths, p))
                {
                    to_auto_detach.push(w.hwnd);
                }
            }
            for raw_hwnd in to_auto_detach {
                self.detach_tab_by_hwnd(app, raw_hwnd);
                strip_changed = false;
            }
            if strip_changed {
                self.refresh_strip(app);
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

    /// Re-glues each recently focused group's strip right behind its document until Office
    /// has finished raising it (see `zfix`). `place_behind` is a no-op when already in place.
    pub fn poll_zfix(&mut self) {
        if self.zfix.is_empty() {
            return;
        }
        let now = Instant::now();
        self.zfix
            .retain(|&(_, _, at)| now.duration_since(at) < ZFIX_WINDOW);
        for &(app, owner_raw, _) in &self.zfix {
            let owner = HWND(owner_raw as *mut c_void);
            let Some(frame) = self.frames.get(&app) else {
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

    /// Closes a tab after making sure the user can see it (activating it if inactive), so a
    /// "Save changes?" prompt appears over the right document. Removal from `Model` happens
    /// later, on HIDE/NAMECHANGE/DESTROY, because the user may click Cancel.
    fn close_tab_shown(
        &mut self,
        app: AppKind,
        raw_hwnd: isize,
        state: TabState,
        is_inactive: bool,
    ) {
        let hwnd = HWND(raw_hwnd as *mut c_void);
        let attached_hwnds: Vec<isize> = self.model.attached(app).map(|t| t.hwnd).collect();
        let attached_count = attached_hwnds.len();
        if state == TabState::Attached {
            if is_inactive && self.model.activate(raw_hwnd) {
                // Make an inactive tab visible and foreground before closing.
                self.sync_group(app);
            } else if win::window::is_window(hwnd) {
                // Always ensure Office owns foreground before closing so its modal
                // "Save your changes?" dialog pops up immediately without flashing.
                if win::window::is_iconic(hwnd) {
                    win::window::show_restore(hwnd);
                }
                win::window::set_foreground(hwnd);
            }
        }
        // With >= 2 attached tabs, reveal the tab that becomes active next behind `Frame`
        // first, so when Office hides the closing window there is no gap where the app
        // behind shows through (and Excel 365 sees another live workbook window, so it
        // destroys the closed `XLMAIN` cleanly with no grey shell or bare "Excel" title).
        // Excel then closes ONLY this workbook / Protected View window via COM (a raw
        // `WM_CLOSE` on an OffTab-managed `XLMAIN` quits the entire `EXCEL.EXE`).
        if state == TabState::Attached && attached_count >= 2 {
            if let Some(sib_raw) = pick_close_sibling(&attached_hwnds, raw_hwnd) {
                if let Some((frame_hwnd, dr)) = self
                    .frames
                    .get(&app)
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
        if app == AppKind::Excel && state == TabState::Attached && attached_count >= 2 {
            let raw_title = win::window::window_text(hwnd);
            self.excel_closer.close_tab(hwnd, raw_title);
        } else {
            adopt::request_close(hwnd);
        }
    }

    /// Result of a background `Saved` check for an inactive tab the user asked to close.
    fn on_saved_state(&mut self, app: AppKind, raw_hwnd: isize, saved: office_com::SavedState) {
        let hwnd = HWND(raw_hwnd as *mut c_void);
        let Some(tab) = self.model.tab(raw_hwnd) else {
            return;
        };
        if tab.state != TabState::Attached || !win::window::is_window(hwnd) {
            return;
        }
        let still_inactive = self
            .model
            .group(app)
            .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
            .is_some_and(|t| t.hwnd != raw_hwnd);
        if saved == office_com::SavedState::Saved && still_inactive {
            // Nothing to save: close it where it is; the current tab stays on screen.
            if app == AppKind::Excel {
                let raw_title = win::window::window_text(hwnd);
                self.excel_closer.close_tab(hwnd, raw_title);
            } else {
                adopt::request_close(hwnd);
            }
            return;
        }
        self.close_tab_shown(app, raw_hwnd, TabState::Attached, still_inactive);
    }

    /// Parks a bare-title window until Office names its document. If it is a new document of
    /// an open group, cloak it right away so its staged first paint is never visible.
    fn park_bare(&mut self, app: AppKind, raw: isize) {
        self.pending_bare.insert(raw);
        if self.precloaked_at.contains_key(&raw) || self.reveal_candidate_prev(app).is_none() {
            return;
        }
        if cloak::request(HWND(raw as *mut c_void), true) {
            self.precloaked_at.insert(raw, Instant::now());
        }
    }

    /// Drops a pre-cloak record and makes the window visible again if it is still cloaked.
    fn forget_precloak(&mut self, raw: isize) {
        if self.precloaked_at.remove(&raw).is_some() {
            let hwnd = HWND(raw as *mut c_void);
            if win::window::is_window(hwnd) {
                cloak::uncloak_if_cloaked(hwnd);
            }
        }
    }

    /// Windows of `app`'s tabs, so COM calls reach the instances that own them.
    fn com_hints(&self, app: AppKind) -> Vec<isize> {
        self.model
            .group(app)
            .map(|g| g.tabs.iter().map(|t| t.hwnd).collect())
            .unwrap_or_default()
    }

    /// Active attached tab to keep on screen while a new window of `app` paints, if the group
    /// is open and that tab is really visible; `None` means adopt and show immediately.
    fn reveal_candidate_prev(&self, app: AppKind) -> Option<isize> {
        let frame = self.frames.get(&app)?;
        if frame.is_minimized_group() || win::window::is_iconic(frame.hwnd()) {
            return None;
        }
        let active = self
            .model
            .group(app)
            .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
            .filter(|t| t.state == TabState::Attached)?;
        let h = HWND(active.hwnd as *mut c_void);
        (win::window::is_window(h)
            && win::window::is_visible(h)
            && !win::window::is_iconic(h)
            && !cloak::is_cloaked(h))
        .then_some(active.hwnd)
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
            let still_tab = self
                .model
                .tab(r.hwnd)
                .is_some_and(|t| t.state == TabState::Attached);
            if !win::window::is_window(hwnd) || !still_tab {
                continue;
            }
            let active_now = self
                .model
                .group(r.app)
                .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                .map(|t| t.hwnd);
            if active_now == Some(r.prev_active) {
                self.model.activate(r.hwnd);
            }
            // Either reveals the new tab or (user switched meanwhile) keeps it concealed.
            self.sync_group(r.app);
        }
    }

    /// Fast re-check timer period, or `None` when nothing needs it (zero extra wakeups).
    /// 25ms while a strip is being re-glued after a focus change; 150ms while a bare-title
    /// window is parked.
    pub fn fast_poll_interval(&self) -> Option<u32> {
        if !self.zfix.is_empty() || !self.reveal.is_empty() || !self.precloaked_at.is_empty() {
            Some(25)
        } else if !self.pending_bare.is_empty() {
            Some(150)
        } else {
            None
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
    /// Safety net for z-order changes Windows sends no foreground event for (an app that is
    /// already foreground being raised again, a restore racing another app's restore): the
    /// strip of the foreground document must be the first visible window below it, or the
    /// user sees another app's strip on top of this document and clicks land there.
    pub fn check_strip_zorder(&mut self) {
        let fg = win::window::foreground();
        let Some((app, owner)) = self.find_managed_owner(fg) else {
            return;
        };
        // Only the document itself (not its dialogs), and not while a new tab is being revealed.
        if fg != owner || self.reveal.iter().any(|r| r.hwnd == owner.0 as isize) {
            return;
        }
        let Some(frame) = self.frames.get(&app) else {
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
        let group: Vec<isize> = self.model.attached(app).map(|t| t.hwnd).collect();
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
            "strip {app:?} not behind foreground {:?} (found {:?}); re-gluing",
            owner.0, cur.0
        ));
        self.on_foreground(owner);
    }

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

    /// Ctrl+Tab / Ctrl+Shift+Tab from the add-in: select the next / previous tab on the strip
    /// of the group that holds `raw`, wrapping around like Chrome.
    fn cycle_tab(&mut self, raw: isize, forward: bool) {
        let Some(app) = self.model.app_of(raw) else {
            return;
        };
        if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
            return;
        }
        let next = self.model.group(app).and_then(|group| {
            let order = visual_order(group);
            let current = group
                .active
                .and_then(|a| order.iter().position(|&i| i == a))
                .or_else(|| {
                    order
                        .iter()
                        .position(|&i| group.tabs.get(i).is_some_and(|t| t.hwnd == raw))
                })?;
            layout::cycle_index(order.len(), current, forward)
        });
        crate::trace::log(format_args!(
            "cycle tab {app:?} forward={forward} -> {next:?}"
        ));
        if let Some(visual_index) = next {
            self.handle(app, FrameMsg::SelectTab(visual_index));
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
        crate::trace::log(format_args!("frame msg {app:?} {msg:?}"));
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
                    if state == TabState::Attached && is_inactive {
                        // Ask Office first: an inactive tab with nothing to save closes in the
                        // background (see `on_saved_state`); only an unsaved one is shown.
                        self.saved_checker.request(app, raw_hwnd);
                    } else {
                        self.close_tab_shown(app, raw_hwnd, state, is_inactive);
                    }
                }
            }
            FrameMsg::NewTab => {
                // Target the instance the user sees (prefer the active tab's window).
                let hint = self
                    .model
                    .group(app)
                    .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                    .map(|t| t.hwnd)
                    .or_else(|| self.com_hints(app).first().copied());
                office_com::spawn_new_document(app, hint);
            }
            FrameMsg::Minimize => {
                let active_doc = self
                    .model
                    .group(app)
                    .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                    .filter(|t| t.state == TabState::Attached)
                    .map(|t| HWND(t.hwnd as *mut c_void));
                if let Some(doc) = active_doc.filter(|&h| win::window::is_window(h)) {
                    self.minimize_group_chrome(app, doc, true);
                } else if let Some(frame) = self.frames.get(&app) {
                    // SAFETY: live frame handle fallback when no attached doc exists.
                    let _ = unsafe { ShowWindow(frame.hwnd(), SW_MINIMIZE) };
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
                    if state == TabState::Attached {
                        // Any "Save changes?" prompt must appear over a visible document.
                        cloak::uncloak_if_cloaked(hwnd);
                        if win::window::is_iconic(hwnd) {
                            win::window::show_restore(hwnd);
                        } else if !win::window::is_visible(hwnd) {
                            win::window::show_window(hwnd);
                        }
                    }
                    adopt::request_close(hwnd);
                }
            }
            FrameMsg::Detach(visual_index) => self.detach_tab(app, visual_index),
            FrameMsg::Reattach(visual_index) => self.reattach_tab(app, visual_index),
            FrameMsg::MergeAll => self.merge_all(app),
            FrameMsg::ReorderTab { from, to } => {
                if self.model.reorder_attached(app, from, to) {
                    self.refresh_strip(app);
                }
            }
            FrameMsg::FinishTabDrag => {
                if let Some(frame) = self.frames.get(&app) {
                    if !frame.is_minimized_group() {
                        let active_doc = self
                            .model
                            .group(app)
                            .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                            .filter(|t| t.state == TabState::Attached)
                            .map(|t| HWND(t.hwnd as *mut c_void));
                        if let Some(doc) = active_doc.filter(|&h| win::window::is_window(h)) {
                            win::window::set_foreground(doc);
                            win::window::place_behind(frame.hwnd(), doc);
                        }
                    }
                }
            }
            FrameMsg::BeginTearOff {
                index,
                screen_x,
                screen_y,
            } => self.begin_tear_off(app, index, screen_x, screen_y),
            FrameMsg::EndTearOff { hwnd, reattach_at } => {
                if let Some(slot) = reattach_at {
                    self.reattach_tab_by_hwnd(app, hwnd, Some(slot));
                } else {
                    self.finalize_detach(app, hwnd);
                }
            }
        }
    }

    fn begin_tear_off(&mut self, app: AppKind, visual_index: usize, screen_x: i32, screen_y: i32) {
        let Some(tab) = self
            .tab_at_visual_index(app, visual_index)
            .filter(|(_, t)| t.state == TabState::Attached)
            .map(|(_, t)| t.clone())
        else {
            return;
        };
        let monitors = win::discover::display_monitors();
        let monitor = monitor_for_point(&monitors, screen_x, screen_y);
        let dpi = self.frames.get(&app).map(|f| f.dpi()).unwrap_or(96);
        let (target_rect, grab_x, grab_y) =
            layout::detached_window_rect(screen_x, screen_y, tab.original_rect, monitor, dpi);

        self.clear_taskbar_tracking(app, tab.hwnd);
        // Release WITHOUT SetForegroundWindow so `Frame` keeps `SetCapture` unbroken while
        // moving the detached Office window live under the user's cursor.
        adopt::release_at(&tab, target_rect, false, &mut self.persisted);
        self.model.detach(tab.hwnd);

        if self.model.attached(app).next().is_none() {
            self.frames.remove(&app);
            self.finalize_detach(app, tab.hwnd);
            return;
        }
        self.sync_group_inner(app, false);

        let detached_hwnd = HWND(tab.hwnd as *mut c_void);
        let attached_to_drag = self
            .frames
            .get(&app)
            .is_some_and(|f| f.attach_tear_off_drag(detached_hwnd, grab_x, grab_y));
        if !attached_to_drag {
            // User already released mouse button before BeginTearOff was drained.
            self.finalize_detach(app, tab.hwnd);
        }
    }

    fn finalize_detach(&mut self, _app: AppKind, raw_hwnd: isize) {
        if let Some(path) = self.model.tab(raw_hwnd).and_then(|t| t.path.clone()) {
            insert_detached_path(&mut self.persisted.detached_paths, &path);
            if let Err(e) = state::save(&paths::state_file(), &self.persisted) {
                eprintln!("không lưu được danh sách tab đã tách ({e})");
            }
        }
        let hwnd = HWND(raw_hwnd as *mut c_void);
        if win::window::is_window(hwnd) {
            // The window follows the cursor at the document's full size, so a drop low on the
            // screen leaves its status bar and sheet tabs off-screen: pull it fully back on.
            if !win::window::is_iconic(hwnd) && !win::window::is_zoomed(hwnd) {
                if let Some(r) = win::window::get_rect(hwnd) {
                    let fitted = layout::clamp_to_monitors(r, &win::discover::display_monitors());
                    if fitted != r {
                        win::window::set_rect_async(hwnd, fitted);
                    }
                }
            }
            win::window::set_foreground(hwnd);
        }
    }

    fn detach_tab(&mut self, app: AppKind, visual_index: usize) {
        let Some(raw_hwnd) = self
            .tab_at_visual_index(app, visual_index)
            .filter(|(_, t)| t.state == TabState::Attached)
            .map(|(_, t)| t.hwnd)
        else {
            return;
        };
        self.detach_tab_by_hwnd(app, raw_hwnd);
    }

    fn detach_tab_by_hwnd(&mut self, app: AppKind, raw_hwnd: isize) {
        let Some(tab) = self
            .model
            .tab(raw_hwnd)
            .filter(|t| t.state == TabState::Attached)
            .cloned()
        else {
            return;
        };

        self.clear_taskbar_tracking(app, tab.hwnd);
        let was_maximized = tab.original.style & WS_MAXIMIZE.0 != 0;
        if was_maximized {
            let monitors = win::discover::display_monitors();
            let frame_rect = self
                .frames
                .get(&app)
                .and_then(|f| f.rect())
                .unwrap_or(tab.original_rect);
            let cx = (frame_rect.left + frame_rect.right) / 2;
            let cy = frame_rect.top + 80;
            let monitor = monitor_for_point(&monitors, cx, cy);
            let dpi = self.frames.get(&app).map(|f| f.dpi()).unwrap_or(96);
            let (rect, _, _) =
                layout::detached_window_rect(cx, cy, tab.original_rect, monitor, dpi);
            adopt::release_at(&tab, rect, false, &mut self.persisted);
        } else {
            adopt::release(&tab, &mut self.persisted);
        }
        self.model.detach(tab.hwnd);

        // Spec §8.1: detaching the last attached tab hides the app's tab strip.
        if self.model.attached(app).next().is_none() {
            self.frames.remove(&app);
        } else {
            self.sync_group_inner(app, false);
        }
        self.finalize_detach(app, tab.hwnd);
    }

    fn reattach_tab(&mut self, app: AppKind, visual_index: usize) {
        let Some(raw_hwnd) = self
            .tab_at_visual_index(app, visual_index)
            .filter(|(_, t)| t.state == TabState::Detached)
            .map(|(_, t)| t.hwnd)
        else {
            return;
        };
        self.reattach_tab_by_hwnd(app, raw_hwnd, None);
    }

    /// "Gộp tất cả cửa sổ vào đây": every detached tab of `app` comes back into the group, and
    /// any document window of `app` the group does not know yet is offered for adoption. The
    /// tab that was active stays active.
    fn merge_all(&mut self, app: AppKind) {
        let was_active = self
            .model
            .group(app)
            .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
            .map(|t| t.hwnd);
        let detached: Vec<isize> = self
            .model
            .group(app)
            .map(|g| {
                g.tabs
                    .iter()
                    .filter(|t| t.state == TabState::Detached)
                    .map(|t| t.hwnd)
                    .collect()
            })
            .unwrap_or_default();
        // Bring them back quietly: each one taking the foreground would queue foreground
        // events that then flip the active tab back and forth after the merge.
        for raw in detached {
            self.reattach_tab_inner(app, raw, None, false);
        }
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
        self.sync_group(app);
    }

    fn reattach_tab_by_hwnd(&mut self, app: AppKind, raw_hwnd: isize, insert_slot: Option<usize>) {
        self.reattach_tab_inner(app, raw_hwnd, insert_slot, true);
    }

    /// Puts a detached tab back into the group at `insert_slot`. With `focus`, it becomes the
    /// active tab and takes the foreground; without, the group stays as it is around it.
    fn reattach_tab_inner(
        &mut self,
        app: AppKind,
        raw_hwnd: isize,
        insert_slot: Option<usize>,
        focus: bool,
    ) {
        let Some(path) = self
            .model
            .tab(raw_hwnd)
            .filter(|t| t.state == TabState::Detached)
            .map(|t| t.path.clone())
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

        let register_tb = self.taskbar_owner.get(&app).is_none();
        match adopt::adopt(hwnd, app, doc_rect, register_tb, &mut self.persisted) {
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
                if let Some(slot) = insert_slot {
                    let attached_hwnds: Vec<isize> =
                        self.model.attached(app).map(|t| t.hwnd).collect();
                    if let Some(from_idx) = attached_hwnds.iter().position(|&h| h == raw_hwnd) {
                        let to_idx = slot.min(attached_hwnds.len().saturating_sub(1));
                        self.model.reorder_attached(app, from_idx, to_idx);
                    }
                }
                if focus {
                    self.model.activate(raw_hwnd);
                }
                if let Some(path) = &path {
                    if remove_detached_path(&mut self.persisted.detached_paths, path) {
                        if let Err(e) = state::save(&paths::state_file(), &self.persisted) {
                            eprintln!("không lưu được trạng thái sau khi nhập lại tab ({e})");
                        }
                    }
                }
                self.update_watched_hwnds();
                self.sync_group_inner(app, focus);
                if !self.sandbox_only && path.is_none() {
                    self.path_resolver.request(app, self.com_hints(app));
                }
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
        let previews = build_previews(group, &all_titles, &order);
        let detached: Vec<bool> = order
            .iter()
            .map(|&i| group.tabs[i].state == TabState::Detached)
            .collect();
        let visual_active = group
            .active
            .and_then(|a| order.iter().position(|&idx| idx == a));
        frame.set_tabs_with_states(titles, detached, visual_active);
        frame.set_previews(previews);
        frame.set_detached_count(detached_count(group));
        frame.redraw();
    }

    /// Synchronizes an app's frame and Office windows with `Model` in Chrome mode:
    /// projects only `Attached` tabs on the strip, assigns the single taskbar/dock preview
    /// to the active tab (`WS_EX_APPWINDOW` + `!WS_EX_TOOLWINDOW`), hides inactive attached
    /// tabs from the taskbar/dock (`WS_EX_TOOLWINDOW` + `DeleteTab`) while keeping them warm
    /// for 0ms instant switching, and repaints the tab strip.
    pub fn sync_group(&mut self, app: AppKind) {
        self.sync_group_inner(app, true);
    }

    fn sync_group_inner(&mut self, app: AppKind, take_foreground: bool) {
        let Some(frame) = self.frames.get(&app) else {
            return;
        };
        let Some(group) = self.model.group(app) else {
            return;
        };

        let all_titles = self.model.display_titles(app);
        let order = visual_order(group);
        let titles: Vec<String> = order.iter().map(|&i| all_titles[i].clone()).collect();
        let previews = build_previews(group, &all_titles, &order);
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
        let dragging_tab = frame.is_dragging_tab();

        frame.set_tabs_with_states(titles, detached, visual_active);
        frame.set_previews(previews);
        frame.set_detached_count(detached_count(group));
        frame.set_group_docs(active_hwnd, all_attached.clone());

        if minimized_group {
            return;
        }

        // Chrome-style single-preview ownership with zero 2-preview flash and zero
        // `WS_EX_TOOLWINDOW` / `WM_SHOWWINDOW(FALSE)` disruptions to Excel 365's NetUI chrome:
        // 1. Raise & show `doc` at `rect` FIRST (via `ShowWindow(SW_SHOWNA)` when hidden so
        //    `WM_SHOWWINDOW(TRUE, 0)` is always delivered; covers old active tab -> 0px flash).
        // 2. Synchronously `SWP_HIDEWINDOW` + `DeleteTab` every inactive attached tab SECOND so
        //    ONLY 1 `WS_VISIBLE` window exists per tabbed group (zero stale dock previews, zero peek).
        // 3. Ensure `doc` owns the single taskbar/dock preview (`WS_EX_APPWINDOW` + `AddTab`).
        if let (Some(doc), Some(rect)) = (active_hwnd, doc_rect) {
            if take_foreground && !dragging_tab {
                adopt::activate_tab(doc, rect);
                win::window::place_behind(frame_hwnd, doc);
            } else {
                adopt::show_tab_behind_frame(doc, frame_hwnd, rect);
            }
            for &other in &all_attached {
                if other != doc {
                    Self::conceal_inactive_tab(
                        &mut self.taskbar_hidden,
                        app,
                        other,
                        doc,
                        Some(rect),
                    );
                }
            }
            let active_raw = doc.0 as isize;
            let active_known = self.taskbar_owner.get(&app) == Some(&active_raw)
                && !self.taskbar_hidden.contains(&active_raw);
            adopt::sync_taskbar_visible(doc, true, active_known);
            self.taskbar_owner.insert(app, active_raw);
            self.taskbar_hidden.remove(&active_raw);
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

pub(crate) fn pick_close_sibling(attached_hwnds: &[isize], closing_hwnd: isize) -> Option<isize> {
    if attached_hwnds.len() < 2 {
        return None;
    }
    // Same neighbour `Model::remove` activates next: the right one, or the left one when
    // closing the last tab. Revealing any other tab would flash it before the real switch.
    match attached_hwnds.iter().position(|&h| h == closing_hwnd) {
        Some(pos) if pos + 1 < attached_hwnds.len() => Some(attached_hwnds[pos + 1]),
        Some(pos) => Some(attached_hwnds[pos - 1]),
        None => attached_hwnds.first().copied(),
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

/// Tabs of the group that live as standalone windows (not shown on the strip).
fn detached_count(group: &Group) -> usize {
    group
        .tabs
        .iter()
        .filter(|t| t.state == TabState::Detached)
        .count()
}

pub(crate) fn visual_order(group: &Group) -> Vec<usize> {
    // Pure Chrome behavior: the tab strip displays ONLY attached tabs belonging to this
    // tabbed window. Detached tabs become standalone windows with their own taskbar/dock
    // preview and can be dragged right back onto the strip to re-dock.
    group
        .tabs
        .iter()
        .enumerate()
        .filter_map(|(i, t)| (t.state == TabState::Attached).then_some(i))
        .collect()
}

fn monitor_for_point(monitors: &[Rect], x: i32, y: i32) -> Rect {
    monitors
        .iter()
        .copied()
        .find(|m| x >= m.left && x < m.right && y >= m.top && y < m.bottom)
        .or_else(|| monitors.first().copied())
        .unwrap_or(Rect {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1080,
        })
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

/// Hover card contents per tab, in strip order: name, where the file lives, and the window
/// to show a live thumbnail of (none for the active tab: it is already on screen).
fn build_previews(group: &Group, all_titles: &[String], order: &[usize]) -> Vec<TabPreview> {
    order
        .iter()
        .map(|&i| {
            let tab = &group.tabs[i];
            TabPreview {
                title: all_titles[i].clone(),
                subtitle: tab
                    .path
                    .as_deref()
                    .map(offtab_core::model::location_label)
                    .unwrap_or_default(),
                source: (group.active != Some(i)).then_some(tab.hwnd),
            }
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;
    use offtab_core::layout::Rect;
    use offtab_core::model::Tab;
    use offtab_core::style::WindowStyles;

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
    fn ctrl_tab_cycles_through_attached_tabs_and_wraps() {
        let mut app = App::new(true, PersistedState::default());
        for (hwnd, title) in [(101, "A - Word"), (103, "B - Word"), (105, "C - Word")] {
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
        let active = |app: &App| app.model.group(AppKind::Word).unwrap().active;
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
    fn visual_order_projects_only_attached_tabs_like_chrome() {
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
        // Pure Chrome strip: only attached tabs [A(0), C(2)]; detached B is standalone.
        assert_eq!(order, vec![0, 2]);
        assert_eq!(
            app.tab_at_visual_index(AppKind::Word, 1).unwrap().1.hwnd,
            105
        );
        assert!(app.tab_at_visual_index(AppKind::Word, 2).is_none());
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

    #[test]
    fn host_initiated_minimize_guard_suppresses_async_bounce_and_clears_on_restore() {
        let mut app = App::new(false, PersistedState::default());
        assert!(!app.is_minimize_suppressed(AppKind::Word));
        app.last_minimized.insert(
            AppKind::Word,
            MinimizeGuard {
                hwnd: 123_456_789, // non-iconic fake HWND simulates pre-SC_MINIMIZE async window
                at: Instant::now(),
                host_initiated: true,
            },
        );
        assert!(app.is_minimize_suppressed(AppKind::Word));
        // Clearing on restore immediately ends suppression.
        app.last_minimized.remove(&AppKind::Word);
        assert!(!app.is_minimize_suppressed(AppKind::Word));
    }

    #[test]
    fn minimize_group_chrome_arms_guard_and_preserves_tabs_in_model() {
        let mut app = App::new(false, PersistedState::default());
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
        let doc = HWND(101 as *mut c_void);
        app.minimize_group_chrome(AppKind::Word, doc, true);
        let guard = app.last_minimized.get(&AppKind::Word).copied().unwrap();
        assert_eq!(guard.hwnd, 101);
        assert!(guard.host_initiated);
        assert!(app.is_minimize_suppressed(AppKind::Word));
        // on_minimized arriving shortly after host-initiated minimize must not drop or re-arm.
        app.on_minimized(doc);
        let guard_after = app.last_minimized.get(&AppKind::Word).copied().unwrap();
        assert_eq!(guard_after.at, guard.at);
        assert_eq!(app.model.group(AppKind::Word).unwrap().tabs.len(), 2);
    }

    #[test]
    fn taskbar_owner_and_hidden_tracking_clear_on_removal_and_group_release() {
        let mut app = App::new(false, PersistedState::default());
        for (hwnd, title) in [(201, "A.docx - Word"), (203, "B.docx - Word")] {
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
        app.taskbar_owner.insert(AppKind::Word, 201);
        app.taskbar_hidden.insert(203);

        app.remove_dead_hwnd(201);
        assert_eq!(app.taskbar_owner.get(&AppKind::Word), None);
        assert!(app.taskbar_hidden.contains(&203));

        app.release_group(AppKind::Word);
        assert!(app.taskbar_owner.is_empty());
        assert!(app.taskbar_hidden.is_empty());
    }

    #[test]
    fn reattach_and_reorder_places_tab_at_requested_drop_slot() {
        let mut app = App::new(false, PersistedState::default());
        for (hwnd, title) in [
            (301, "A.docx - Word"),
            (303, "B.docx - Word"),
            (305, "C.docx - Word"),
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
        assert!(app.model.detach(305));
        assert!(app.model.reattach(305));
        let attached: Vec<isize> = app.model.attached(AppKind::Word).map(|t| t.hwnd).collect();
        let from = attached.iter().position(|&h| h == 305).unwrap();
        assert!(app.model.reorder_attached(AppKind::Word, from, 0));
        let after: Vec<isize> = app.model.attached(AppKind::Word).map(|t| t.hwnd).collect();
        assert_eq!(after, vec![305, 301, 303]);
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
}
