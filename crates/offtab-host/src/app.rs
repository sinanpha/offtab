use std::collections::{BTreeMap, BTreeSet};
use std::ffi::c_void;
use std::path::Path;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Arc;
use std::time::{Duration, Instant};

use offtab_core::app::AppKind;
use offtab_core::filter;
use offtab_core::ipc::ClientMsg;
use offtab_core::layout::{self, Rect, STRIP_HEIGHT_DIP};
use offtab_core::model::{Group, GroupId, Model, Tab};
use offtab_core::state::{self, GroupGeometry, PersistedState};
use offtab_core::style::WindowStyles;
use windows::Win32::Foundation::{E_INVALIDARG, HWND};
use windows::Win32::UI::WindowsAndMessaging::{
    IsZoomed, ShowWindow, SW_MAXIMIZE, SW_MINIMIZE, SW_RESTORE,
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
    frames: BTreeMap<GroupId, Frame>,
    persisted: PersistedState,
    sandbox_only: bool,
    ppt_slideshow_windows: BTreeSet<isize>,
    ppt_slideshow_suspended: bool,
    ppt_suspended_hwnds: Vec<isize>,
    /// Active tab of each PowerPoint group when the slide show started.
    ppt_suspended_active: Vec<isize>,
    /// Open add-in connections per Office process id. Counted, not a set: an add-in that
    /// reconnects can say hello on its new pipe before its old pipe is seen closing.
    connected_clients: BTreeMap<u32, usize>,
    ever_had_ipc_client: bool,
    last_moved_fix: BTreeMap<isize, (Rect, Instant)>,
    /// Active documents Office moved again right after OffTab put them back below the strip,
    /// with when to look again: the move that ends such a burst must not be lost.
    moved_recheck: BTreeMap<isize, Instant>,
    /// The active document the user is dragging / resizing by its own title bar or edges (seen
    /// in its move / size loop), until its `MoveSizeEnd` is handled.
    doc_dragging: Option<isize>,
    /// Last time the group was fitted to a Snap zone of a document: (doc, zone, when).
    last_zone_fill: Option<(isize, Rect, Instant)>,
    /// The group whose `+` was clicked, for the app, and when: the next document window of that
    /// app joins it, even if Office briefly re-activates a window of another group first.
    new_tab_target: Option<NewTabTarget>,
    last_minimized: BTreeMap<GroupId, MinimizeGuard>,
    /// The tab of each group that owns the group's single taskbar button.
    taskbar_owner: BTreeMap<GroupId, isize>,
    taskbar_hidden: BTreeSet<isize>,
    path_resolver: office_com::PathResolver,
    excel_closer: office_com::ExcelCloser,
    /// Excel windows OffTab asked to close, and when: until they are gone (or the user had
    /// time to cancel a "Save changes?" prompt) they no longer count as workbooks staying open.
    excel_closing: BTreeMap<isize, Instant>,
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
    zfix: Vec<(GroupId, isize, Instant)>,
    /// Newly opened documents kept DWM-cloaked while they paint for the first time, with the
    /// active tab they will replace. Excel shows a brand-new workbook window immediately and
    /// paints it in stages (white, grey body, grid, Ribbon) for ~200ms; revealing it only once
    /// painted turns "+" / File > Open into one instant switch instead of a visible build-up.
    reveal: Vec<PendingReveal>,
    group_drag: Option<GroupDrag>,
    /// Size of the document when its move/size loop began, and whether the loop has since
    /// changed it (a resize by its edge, never a group drop).
    doc_drag_size: Option<(i32, i32)>,
    doc_drag_resized: bool,
}

/// A `+` click waiting for its new document window (see `App::new_tab_target`).
struct NewTabTarget {
    app: AppKind,
    group: GroupId,
    at: Instant,
    /// Set by the request when Office turned it down (busy): no window is coming.
    gave_up: Arc<AtomicBool>,
}

struct PendingReveal {
    group: GroupId,
    hwnd: isize,
    /// Active tab when the new window appeared; if the user switches elsewhere meanwhile, the
    /// new tab simply stays an ordinary (concealed) inactive tab.
    prev_active: isize,
    since: Instant,
}

/// Where a newly created group frame goes.
#[derive(Clone, Copy, Debug)]
enum FramePlacement {
    /// The app's remembered group rect (else the seed document's), opened maximized.
    Remembered,
    /// Exactly this rect, not maximized (a group torn off a strip).
    Floating(Rect),
}

/// A group whose frame follows the cursor: a tab torn off a strip (or a lone tab taking its
/// own group's window along). The strip it was pulled from keeps the mouse capture.
#[derive(Clone, Copy, Debug)]
struct GroupDrag {
    /// The group being dragged.
    group: GroupId,
    /// The group whose strip holds the mouse capture and reports the drag.
    source: GroupId,
    /// The strip showing a drop indicator, if any.
    target: Option<GroupId>,
}

/// Minimum time a new document stays cloaked so its first paint (Ribbon included) completes.
const REVEAL_MIN: Duration = Duration::from_millis(260);

/// How long after a foreground change the strip keeps being re-glued to its document.
const ZFIX_WINDOW: Duration = Duration::from_millis(600);
/// How long after a `+` click a new document window still joins that group (Office can take
/// a few seconds to show it, longer on a cold start).
const NEW_TAB_TARGET_TTL: Duration = Duration::from_secs(15);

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
            ppt_suspended_active: Vec::new(),
            connected_clients: BTreeMap::new(),
            ever_had_ipc_client: false,
            last_moved_fix: BTreeMap::new(),
            moved_recheck: BTreeMap::new(),
            doc_dragging: None,
            last_zone_fill: None,
            new_tab_target: None,
            last_minimized: BTreeMap::new(),
            taskbar_owner: BTreeMap::new(),
            taskbar_hidden: BTreeSet::new(),
            path_resolver: office_com::PathResolver::new(),
            excel_closer: office_com::ExcelCloser::new(),
            excel_closing: BTreeMap::new(),
            saved_checker: office_com::SavedChecker::new(),
            pending_bare: BTreeSet::new(),
            precloaked_at: BTreeMap::new(),
            zfix: Vec::new(),
            reveal: Vec::new(),
            group_drag: None,
            doc_drag_size: None,
            doc_drag_resized: false,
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

    fn clear_taskbar_tracking(&mut self, raw: isize) {
        self.taskbar_hidden.remove(&raw);
        self.taskbar_owner.retain(|_, owner| *owner != raw);
    }

    /// The group's active tab window.
    fn active_doc(&self, gid: GroupId) -> Option<HWND> {
        let group = self.model.group(gid)?;
        group
            .active
            .and_then(|i| group.tabs.get(i))
            .map(|t| HWND(t.hwnd as *mut c_void))
    }

    fn group_app(&self, gid: GroupId) -> Option<AppKind> {
        self.model.group(gid).map(|g| g.app)
    }

    /// Windows of every tab of the group, in strip order.
    fn group_hwnds(&self, gid: GroupId) -> Vec<isize> {
        self.model
            .group(gid)
            .map(|g| g.tabs.iter().map(|t| t.hwnd).collect())
            .unwrap_or_default()
    }

    /// The app's oldest group: the only one whose geometry `state.json` remembers.
    fn primary_group(&self, app: AppKind) -> Option<GroupId> {
        self.model.groups_of(app).first().copied()
    }

    /// `true` while a PowerPoint slide show has released this (PowerPoint) group.
    fn is_ppt_suspended(&self, gid: GroupId) -> bool {
        self.ppt_slideshow_suspended && self.group_app(gid) == Some(AppKind::PowerPoint)
    }

    /// Drops what is kept for a group whose frame goes away (its tabs closed, moved elsewhere
    /// or released): the frame, its minimize guard, taskbar owner and pending re-glues.
    fn forget_group(&mut self, gid: GroupId) {
        self.frames.remove(&gid);
        self.last_minimized.remove(&gid);
        self.taskbar_owner.remove(&gid);
        self.zfix.retain(|&(g, _, _)| g != gid);
        self.reveal.retain(|r| r.group != gid);
        // A drag whose group or capturing strip went away is over. A dragged group that
        // outlives the strip it was pulled from ends the drag as if let go where it is.
        if let Some(drag) = self
            .group_drag
            .filter(|d| d.group == gid || d.source == gid)
        {
            self.group_drag = None;
            for frame in self.frames.values() {
                frame.set_drop_indicator(None);
            }
            if drag.group != gid {
                self.end_group_drag(drag.group, None);
            }
        }
        // "Merge all" greys out on a group left alone in its app.
        for app in AppKind::ALL {
            self.update_merge_flags(app);
        }
    }

    /// Chrome-style minimize for a tabbed group: hides `Frame` and the group's inactive tabs
    /// (which already have `WS_EX_TOOLWINDOW` and no taskbar preview), arms the 350ms
    /// host-initiated bounce guard, and minimizes ONLY `active_doc` (`SC_MINIMIZE`) so
    /// 1 single preview remains lit on the taskbar/dock while other groups stay untouched.
    fn minimize_group_chrome(
        &mut self,
        gid: GroupId,
        active_doc: HWND,
        also_minimize_active: bool,
    ) {
        self.last_minimized.insert(
            gid,
            MinimizeGuard {
                hwnd: active_doc.0 as isize,
                at: Instant::now(),
                host_initiated: true,
            },
        );
        if let Some(frame) = self.frames.get(&gid) {
            frame.hide_for_minimize();
        }
        let inactive: Vec<HWND> = self
            .group_hwnds(gid)
            .into_iter()
            .map(|raw| HWND(raw as *mut c_void))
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
    fn is_minimize_suppressed(&self, gid: GroupId) -> bool {
        let Some(&guard) = self.last_minimized.get(&gid) else {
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
        let mut hwnds: Vec<isize> = self
            .model
            .group_ids()
            .into_iter()
            .flat_map(|gid| self.group_hwnds(gid))
            .collect();
        hwnds.extend(self.ppt_slideshow_windows.iter().copied());
        crate::watch::set_tracked_hwnds(hwnds);
    }

    /// Remembers where the app's group is, for its next start. Only the app's oldest group
    /// does (`gid` may already be gone from `Model`: group ids only grow, so it was the oldest
    /// when no remaining group of `app` is older).
    fn persist_group_geometry(&mut self, gid: GroupId, app: AppKind) {
        if self.primary_group(app).is_some_and(|p| p < gid) {
            return;
        }
        let Some(frame) = self.frames.get(&gid) else {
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

    fn ensure_frame(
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
    fn begin_adopt(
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
    fn remember_new_tab_target(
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
    fn take_new_tab_target(&mut self, app: AppKind, now: Instant) -> Option<GroupId> {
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
    fn finish_adopt(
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
    fn abandon_adopt(&mut self, gid: GroupId, raw: isize, created_new: bool) {
        self.model.remove(raw);
        if created_new && self.model.group(gid).is_none() {
            self.forget_group(gid);
        }
    }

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

    fn on_window_appeared(&mut self, hwnd: HWND) {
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

    fn on_window_hidden(&mut self, hwnd: HWND) {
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

    fn remove_recycled_hwnd(&mut self, raw: isize) {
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

    fn remove_dead_hwnd(&mut self, raw: isize) {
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
    fn front_after_group_closed(&mut self, app: AppKind) {
        let fg = win::window::foreground().0 as isize;
        if let Some(gid) = self.group_to_front_after_close(app, fg) {
            self.sync_group(gid);
        }
    }

    /// The group of `app` to bring forward after one of its groups closed, given the
    /// foreground window then: none when that window belongs to another app.
    fn group_to_front_after_close(&self, app: AppKind, foreground: isize) -> Option<GroupId> {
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

    fn on_minimized(&mut self, hwnd: HWND) {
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

    fn on_restored(&mut self, hwnd: HWND) {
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

    fn on_moved(&mut self, hwnd: HWND) {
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

    /// The user (by the document's own title bar or edges) or Windows Snap moved the active
    /// document to `actual` (its visible bounds): move the group with it instead of snapping it
    /// back. Returns `false` when this is neither, so the caller puts the document back below
    /// the strip.
    fn follow_user_moved_doc(&mut self, gid: GroupId, hwnd: HWND, actual: Rect) -> bool {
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

    fn on_move_size_end(&mut self, hwnd: HWND) {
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
    fn doc_drag_step(&mut self, gid: GroupId, x: i32, y: i32, size: (i32, i32)) {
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
    fn doc_drag_end(&mut self, gid: GroupId, x: i32, y: i32) -> bool {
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
    fn clear_doc_drag(&mut self, gid: GroupId) {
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

    /// Resolves whether `hwnd` is a managed tab or a dialog owned by one, and its group.
    fn find_managed_owner(&self, hwnd: HWND) -> Option<(GroupId, HWND)> {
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

    /// Handles a message or lifecycle notification from `ipc::IpcServer` (add-in DLL).
    pub fn handle_ipc_event(&mut self, ev: IpcEvent) {
        match ev {
            IpcEvent::Client(ClientMsg::Hello { pid, .. }) => {
                *self.connected_clients.entry(pid).or_default() += 1;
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
                if let (Some(gid), Some(existing_app)) =
                    (self.model.group_of(raw), self.model.app_of(raw))
                {
                    if let Some(tab) = self.model.tab_mut(raw) {
                        if path.is_some() {
                            tab.path = path;
                        }
                        let cleaned = clean_tab_title(&title, tab.path.as_deref(), existing_app);
                        if !cleaned.is_empty() {
                            tab.title = cleaned;
                        }
                    }
                    self.refresh_strip(gid);
                    return;
                }

                let monitors = win::discover::display_monitors();
                let Some((gid, created_new, doc_rect)) = self.begin_adopt(app, hwnd, &monitors)
                else {
                    return;
                };
                let register_tb = !self.taskbar_owner.contains_key(&gid);
                match adopt::adopt(hwnd, app, doc_rect, register_tb, &mut self.persisted) {
                    Ok(tab) => {
                        self.finish_adopt(app, tab, Some(title.as_str()), path);
                        self.model.activate(raw);
                        self.update_watched_hwnds();
                        self.sync_group(gid);
                    }
                    Err(e) => {
                        eprintln!("không nhận được cửa sổ từ add-in HWND 0x{:X} ({e})", raw);
                        self.abandon_adopt(gid, raw, created_new);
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
                if let (Some(gid), Some(app)) = (self.model.group_of(raw), self.model.app_of(raw)) {
                    let mut changed = false;
                    if let Some(tab) = self.model.tab_mut(raw) {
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
                    if changed {
                        self.refresh_strip(gid);
                    }
                }
            }
            IpcEvent::Client(ClientMsg::WindowActivated { hwnd: raw }) => {
                if let Some(gid) = self.model.group_of(raw) {
                    if self.is_ppt_suspended(gid) {
                        return;
                    }
                    self.model.touch(gid);
                    let frame_was_minimized = self
                        .frames
                        .get(&gid)
                        .is_some_and(|f| f.restore_if_minimized(false));
                    if frame_was_minimized {
                        self.last_minimized.remove(&gid);
                    }
                    let hwnd = HWND(raw as *mut c_void);
                    let needs_show = !win::window::is_visible(hwnd) || win::window::is_iconic(hwnd);
                    // `Model::activate` only says whether the window is known: a re-activation
                    // of the tab already shown changes nothing and needs no resync.
                    let switched = self.active_doc(gid) != Some(hwnd);
                    if switched {
                        self.model.activate(raw);
                    }
                    if switched || frame_was_minimized || needs_show {
                        self.sync_group(gid);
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
            // One connection of the process ended (each says `Bye` or is seen closing, once).
            IpcEvent::Client(ClientMsg::Bye { pid }) | IpcEvent::ClientDisconnected { pid, .. } => {
                if let Some(n) = self.connected_clients.get_mut(&pid) {
                    *n = n.saturating_sub(1);
                    if *n == 0 {
                        self.connected_clients.remove(&pid);
                    }
                }
                self.prune_closed_tabs();
            }
            IpcEvent::ProcessExited { pid, .. } => {
                self.connected_clients.remove(&pid);
                self.prune_closed_tabs();
            }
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

    /// Closes a tab after making sure the user can see it (activating it if inactive), so a
    /// "Save changes?" prompt appears over the right document. Removal from `Model` happens
    /// later, on HIDE/NAMECHANGE/DESTROY, because the user may click Cancel.
    fn close_tab_shown(&mut self, gid: GroupId, raw_hwnd: isize, is_inactive: bool) {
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
    fn on_saved_state(&mut self, app: AppKind, raw_hwnd: isize, saved: office_com::SavedState) {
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

    /// Parks a bare-title window until Office names its document. If it is a new document of
    /// an open group, cloak it right away so its staged first paint is never visible.
    fn park_bare(&mut self, app: AppKind, raw: isize) {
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
    fn forget_precloak(&mut self, raw: isize) {
        if self.precloaked_at.remove(&raw).is_some() {
            let hwnd = HWND(raw as *mut c_void);
            if win::window::is_window(hwnd) {
                cloak::uncloak_if_cloaked(hwnd);
            }
        }
    }

    /// Windows of `app`'s tabs in every group, so COM calls reach the instances that own them.
    /// Closing group `gid` whole must close its Excel workbooks one by one via COM: another
    /// Excel group is open, and a raw `WM_CLOSE` on a managed `XLMAIN` quits all of Excel.
    fn group_close_uses_excel_com(&self, gid: GroupId) -> bool {
        self.group_app(gid) == Some(AppKind::Excel)
            && self.excel_staying_open(&self.group_hwnds(gid)) > 0
    }

    /// Whether closing Excel window `raw` must go through COM (another workbook stays open:
    /// a raw `WM_CLOSE` on a managed `XLMAIN` would quit `EXCEL.EXE` with it) rather than
    /// `WM_CLOSE` (it is the last one: COM would leave an empty grey "Excel" shell).
    fn excel_close_via_com(&self, raw: isize) -> bool {
        self.excel_staying_open(&[raw]) > 0
    }

    /// Excel workbook windows outside `closing` that are not already on their way out.
    fn excel_staying_open(&self, closing: &[isize]) -> usize {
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

    fn note_excel_closing(&mut self, raw: isize) {
        let now = Instant::now();
        self.excel_closing
            .retain(|_, at| now.duration_since(*at) < EXCEL_CLOSE_PENDING);
        self.excel_closing.insert(raw, now);
    }

    /// Asks Excel to close workbook window `hwnd`, through COM when `via_com`.
    fn close_excel_window(&mut self, hwnd: HWND, via_com: bool) {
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
    fn close_left_excel_shell(&self, hwnd: HWND, asked_to_close: bool) {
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

    fn com_hints(&self, app: AppKind) -> Vec<isize> {
        self.model
            .groups_of(app)
            .into_iter()
            .flat_map(|gid| self.group_hwnds(gid))
            .collect()
    }

    /// Active tab to keep on screen while a new window of the group paints, if the group is
    /// open and that tab is really visible; `None` means adopt and show immediately.
    fn reveal_candidate_prev(&self, gid: GroupId) -> Option<isize> {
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

    /// Fast re-check timer period, or `None` when nothing needs it (zero extra wakeups).
    /// 25ms while a strip is being re-glued after a focus change; 150ms while a bare-title
    /// window is parked.
    pub fn fast_poll_interval(&self) -> Option<u32> {
        if !self.zfix.is_empty()
            || !self.reveal.is_empty()
            || !self.precloaked_at.is_empty()
            || !self.moved_recheck.is_empty()
        {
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
        let pending: Vec<(GroupId, Vec<FrameMsg>)> = self
            .frames
            .iter()
            .filter(|(_, frame)| frame.has_pending_msgs())
            .map(|(&gid, frame)| (gid, frame.drain_msgs()))
            .collect();
        for (gid, msgs) in pending {
            for msg in msgs {
                self.handle(gid, msg);
            }
        }
        self.has_active_work()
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

    /// Ctrl+Tab / Ctrl+Shift+Tab from the add-in: select the next / previous tab on the strip
    /// of the group that holds `raw`, wrapping around like Chrome.
    fn cycle_tab(&mut self, raw: isize, forward: bool) {
        let Some(gid) = self.model.group_of(raw) else {
            return;
        };
        if self.is_ppt_suspended(gid) {
            return;
        }
        let next = self.model.group(gid).and_then(|group| {
            let current = group
                .active
                .or_else(|| group.tabs.iter().position(|t| t.hwnd == raw))?;
            layout::cycle_index(group.tabs.len(), current, forward)
        });
        crate::trace::log(format_args!(
            "cycle tab {gid:?} forward={forward} -> {next:?}"
        ));
        if let Some(index) = next {
            self.handle(gid, FrameMsg::SelectTab(index));
        }
    }

    fn tab_at(&self, gid: GroupId, index: usize) -> Option<&Tab> {
        self.model.group(gid)?.tabs.get(index)
    }

    /// Handles a user interaction from one group's tab strip frame.
    pub fn handle(&mut self, gid: GroupId, msg: FrameMsg) {
        crate::trace::log(format_args!("frame msg {gid:?} {msg:?}"));
        // The strip holding the mouse capture reports a drag, whatever became of its group.
        match msg {
            FrameMsg::TearOffMoved { screen_x, screen_y } => {
                return self.tear_off_moved(screen_x, screen_y);
            }
            FrameMsg::EndTearOff {
                screen_x,
                screen_y,
                drop,
            } => {
                return self.end_tear_off(screen_x, screen_y, drop);
            }
            _ => {}
        }
        let Some(app) = self.group_app(gid) else {
            // The group is gone (its last tab closed meanwhile): only its frame may be left.
            self.forget_group(gid);
            return;
        };
        match msg {
            FrameMsg::SelectTab(index) => {
                let Some(hwnd) = self.tab_at(gid, index).map(|t| t.hwnd) else {
                    return;
                };
                // Also for the tab already active (a click on it, or on the empty strip): the
                // resync brings the group forward and hands the keyboard focus back to Office.
                self.model.activate(hwnd);
                self.sync_group(gid);
            }
            FrameMsg::CloseTab(index) => {
                // Never remove the tab from `Model` here: Office may show "Save changes?"
                // and the user may click Cancel. Removal happens on HIDE/NAMECHANGE/DESTROY.
                let active_idx = self.model.group(gid).and_then(|g| g.active);
                let Some(raw_hwnd) = self.tab_at(gid, index).map(|t| t.hwnd) else {
                    return;
                };
                if active_idx != Some(index) {
                    // Ask Office first: an inactive tab with nothing to save closes in the
                    // background (see `on_saved_state`); only an unsaved one is shown.
                    self.saved_checker.request(app, raw_hwnd);
                } else {
                    self.close_tab_shown(gid, raw_hwnd, false);
                }
            }
            FrameMsg::NewTab => {
                // The new document joins this group. Office often re-activates the window
                // that had the focus (maybe another group's) before it shows the new one, so
                // the most recently used group alone would send it there.
                self.model.touch(gid);
                // Target the instance the user sees (prefer the active tab's window).
                let hint = self
                    .active_doc(gid)
                    .map(|h| h.0 as isize)
                    .or_else(|| self.com_hints(app).first().copied());
                let gave_up = office_com::spawn_new_document(app, hint);
                self.remember_new_tab_target(app, gid, Instant::now(), gave_up);
            }
            FrameMsg::Minimize => {
                if let Some(doc) = self.active_doc(gid).filter(|&h| win::window::is_window(h)) {
                    self.minimize_group_chrome(gid, doc, true);
                } else if let Some(frame) = self.frames.get(&gid) {
                    // SAFETY: live frame handle fallback when no document window exists.
                    let _ = unsafe { ShowWindow(frame.hwnd(), SW_MINIMIZE) };
                }
            }
            FrameMsg::ToggleMaximize => {
                if let Some(frame) = self.frames.get(&gid) {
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
                    if let Some(doc) = self.active_doc(gid) {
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
                let tabs = self.group_hwnds(gid);
                let via_excel_com = self.group_close_uses_excel_com(gid);
                // Give foreground back to the active Office tab first so any modal
                // "Save your changes?" dialog surfaces cleanly without title-bar flashing.
                if let Some(active) = self.active_doc(gid) {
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
                for raw_hwnd in tabs {
                    let hwnd = HWND(raw_hwnd as *mut c_void);
                    if !win::window::is_window(hwnd) {
                        continue;
                    }
                    // Any "Save changes?" prompt must appear over a visible document.
                    cloak::uncloak_if_cloaked(hwnd);
                    if win::window::is_iconic(hwnd) {
                        win::window::show_restore(hwnd);
                    } else if !win::window::is_visible(hwnd) {
                        win::window::show_window(hwnd);
                    }
                    if app == AppKind::Excel {
                        self.close_excel_window(hwnd, via_excel_com);
                    } else {
                        adopt::request_close(hwnd);
                    }
                }
            }
            FrameMsg::MergeAll => self.merge_all(gid),
            FrameMsg::DropGroupOn { target, slot } => {
                // The strip was moved by its empty area and let go on another strip.
                let tg = self
                    .frames
                    .iter()
                    .find(|(_, f)| f.hwnd() == target)
                    .map(|(&g, _)| g)
                    .filter(|&tg| tg != gid && self.group_app(tg) == Some(app));
                if let Some(tg) = tg {
                    self.end_group_drag(gid, Some((tg, slot)));
                }
            }
            FrameMsg::ReorderTab { from, to } => {
                if self.model.reorder(gid, from, to) {
                    self.refresh_strip(gid);
                }
            }
            FrameMsg::FinishTabDrag => {
                if let Some(frame) = self.frames.get(&gid) {
                    if !frame.is_minimized_group() {
                        if let Some(doc) =
                            self.active_doc(gid).filter(|&h| win::window::is_window(h))
                        {
                            win::window::set_foreground(doc);
                            win::window::place_behind(frame.hwnd(), doc);
                        }
                    }
                }
            }
            FrameMsg::Detach(index) => self.detach_tab(gid, index),
            FrameMsg::BeginTearOff {
                index,
                screen_x,
                screen_y,
            } => self.begin_tear_off(gid, index, screen_x, screen_y),
            FrameMsg::TearOffMoved { .. } | FrameMsg::EndTearOff { .. } => {}
        }
    }

    /// "Gộp tất cả cửa sổ vào đây": every other group of the app folds into this one, and any
    /// document window of the app no group knows yet is offered for adoption. The tab that
    /// was active stays active.
    fn merge_all(&mut self, gid: GroupId) {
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
    fn fold_other_groups_into(&mut self, gid: GroupId) {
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

    /// "Tách ra": the tab moves into a new group whose window opens 32 DIP below and to the
    /// right of this one, not maximized. A lone tab stays where it is.
    fn detach_tab(&mut self, gid: GroupId, index: usize) {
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
    fn place_new_group(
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
    fn begin_tear_off(&mut self, gid: GroupId, index: usize, x: i32, y: i32) {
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

    /// The dragged group stays in front of `fg`, the foreground window, when that is another
    /// group's document: Windows puts a window shown by a background app (the new group's)
    /// right behind the foreground one, so the group being dragged would slide under it.
    fn keep_dragged_group_above(&self, dragged: GroupId, fg: HWND) {
        let Some((owner_gid, owner)) = self.find_managed_owner(fg) else {
            return;
        };
        let (Some(frame), Some(doc)) = (
            self.frames.get(&dragged).map(Frame::hwnd),
            self.active_doc(dragged),
        ) else {
            return;
        };
        if owner_gid == dragged || win::window::higher_in_zorder(doc, owner) == doc {
            return;
        }
        win::window::place_above(doc, owner);
        win::window::place_above(frame, doc);
    }

    /// The dragged group's window follows the cursor (moved by the capturing strip); show
    /// where it would land on another strip of the same app.
    fn tear_off_moved(&mut self, x: i32, y: i32) {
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

    fn end_tear_off(&mut self, x: i32, y: i32, drop: bool) {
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
    fn end_group_drag(&mut self, dragged: GroupId, target: Option<(GroupId, usize)>) {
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
    fn drop_target_at(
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
    fn frames_in_zorder(&self, from: HWND, gids: Vec<GroupId>) -> Vec<GroupId> {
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

    /// Updates ONLY the rendered tab labels on `Frame` without touching window visibility,
    /// geometry, or keyboard focus (used for title/AutoSave updates).
    pub fn refresh_strip(&self, gid: GroupId) {
        let (Some(frame), Some(group)) = (self.frames.get(&gid), self.model.group(gid)) else {
            return;
        };
        let titles = self.model.display_titles(gid);
        let previews = build_previews(group, &titles);
        frame.set_tabs(titles, group.active);
        frame.set_previews(previews);
        self.update_merge_flags(group.app);
        frame.redraw();
    }

    /// "Gộp tất cả cửa sổ vào đây" is offered on every group of `app` while it has several.
    fn update_merge_flags(&self, app: AppKind) {
        let groups = self.model.groups_of(app);
        for gid in &groups {
            if let Some(frame) = self.frames.get(gid) {
                frame.set_can_merge(groups.len() > 1);
            }
        }
    }

    /// Synchronizes a group's frame and Office windows with `Model` in Chrome mode:
    /// assigns the single taskbar/dock preview to the active tab (`WS_EX_APPWINDOW` +
    /// `!WS_EX_TOOLWINDOW`), hides inactive tabs from the taskbar/dock (`WS_EX_TOOLWINDOW` +
    /// `DeleteTab`) while keeping them warm for 0ms instant switching, and repaints the strip.
    pub fn sync_group(&mut self, gid: GroupId) {
        self.sync_group_inner(gid, true);
    }

    fn sync_group_inner(&mut self, gid: GroupId, take_foreground: bool) {
        let (Some(frame), Some(group)) = (self.frames.get(&gid), self.model.group(gid)) else {
            return;
        };
        let app = group.app;
        let titles = self.model.display_titles(gid);
        let previews = build_previews(group, &titles);
        let active_hwnd = group
            .active
            .and_then(|i| group.tabs.get(i))
            .map(|t| HWND(t.hwnd as *mut c_void));
        let all_tabs: Vec<HWND> = group
            .tabs
            .iter()
            .map(|t| HWND(t.hwnd as *mut c_void))
            .collect();
        // The add-in reads the group size off the mark: Ctrl+Tab in a one-tab group stays
        // Office's. PowerPoint windows released for a slideshow stay unmarked.
        if !(app == AppKind::PowerPoint && self.ppt_slideshow_suspended) {
            for &h in &all_tabs {
                win::window::set_managed_mark(h, all_tabs.len());
            }
        }

        let doc_rect = frame.document_rect();
        let frame_hwnd = frame.hwnd();
        let minimized_group = frame.is_minimized_group();
        let dragging_tab = frame.is_dragging_tab();

        frame.set_tabs(titles, group.active);
        frame.set_previews(previews);
        frame.set_group_docs(active_hwnd, all_tabs.clone());
        self.update_merge_flags(app);

        if minimized_group {
            return;
        }

        // Chrome-style single-preview ownership with zero 2-preview flash and zero
        // `WS_EX_TOOLWINDOW` / `WM_SHOWWINDOW(FALSE)` disruptions to Excel 365's NetUI chrome:
        // 1. Raise & show `doc` at `rect` FIRST (via `ShowWindow(SW_SHOWNA)` when hidden so
        //    `WM_SHOWWINDOW(TRUE, 0)` is always delivered; covers old active tab -> 0px flash).
        // 2. Synchronously `SWP_HIDEWINDOW` + `DeleteTab` every inactive tab SECOND so
        //    ONLY 1 `WS_VISIBLE` window exists per tabbed group (zero stale dock previews, zero peek).
        // 3. Ensure `doc` owns the single taskbar/dock preview (`WS_EX_APPWINDOW` + `AddTab`).
        if let (Some(doc), Some(rect)) = (active_hwnd, doc_rect) {
            if take_foreground && !dragging_tab {
                adopt::activate_tab(doc, rect);
                win::window::place_behind(frame_hwnd, doc);
            } else {
                adopt::show_tab_behind_frame(doc, frame_hwnd, rect);
            }
            for &other in &all_tabs {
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
            let active_known = self.taskbar_owner.get(&gid) == Some(&active_raw)
                && !self.taskbar_hidden.contains(&active_raw);
            adopt::sync_taskbar_visible(doc, true, active_known);
            self.taskbar_owner.insert(gid, active_raw);
            self.taskbar_hidden.remove(&active_raw);
        }
        frame.redraw();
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

/// Whether the window title is about the file at `path` (its name, with or without the
/// extension), or names no document at all. `false` after Save As renamed the document.
pub(crate) fn path_names_title(path: &str, raw_title: &str, app: AppKind) -> bool {
    let Some(name) = filter::extract_document_name(raw_title, app).filter(|n| !n.is_empty()) else {
        return true;
    };
    let p = Path::new(path);
    let same = |part: Option<&std::ffi::OsStr>| {
        part.and_then(|s| s.to_str())
            .is_some_and(|s| s.trim().eq_ignore_ascii_case(name))
    };
    same(p.file_name()) || same(p.file_stem())
}

pub(crate) fn clean_tab_title(raw_title: &str, path: Option<&str>, app: AppKind) -> String {
    if let Some(p) = path.filter(|p| path_names_title(p, raw_title, app)) {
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

/// How long OffTab leaves a document alone after putting it back below the strip, so it never
/// fights Office move for move.
const MOVED_FIX_PAUSE: Duration = Duration::from_millis(250);

/// How long an Excel window OffTab asked to close stops counting as staying open (long enough
/// for Excel to close it, short enough that a cancelled "Save changes?" counts again).
const EXCEL_CLOSE_PENDING: Duration = Duration::from_secs(15);

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum MovedFix {
    /// Put the document back below the strip now.
    PutBack,
    /// It was put back there a moment ago: look again at this time instead of now.
    RecheckAt(Instant),
}

/// What to do about an active document found away from `expected` (its place below the strip)
/// at `now`, given when it was last put back there (`last`: that place and when).
fn moved_fix(last: Option<(Rect, Instant)>, expected: Rect, now: Instant) -> MovedFix {
    match last {
        Some((rect, at))
            if rect == expected && now.saturating_duration_since(at) < MOVED_FIX_PAUSE =>
        {
            MovedFix::RecheckAt(at + MOVED_FIX_PAUSE)
        }
        _ => MovedFix::PutBack,
    }
}

fn rects_close(a: Rect, b: Rect, tol: i32) -> bool {
    (a.left - b.left).abs() <= tol
        && (a.top - b.top).abs() <= tol
        && (a.right - b.right).abs() <= tol
        && (a.bottom - b.bottom).abs() <= tol
}

/// Hover card contents per tab, in strip order: name, where the file lives, and the window
/// to show a live thumbnail of (none for the active tab: it is already on screen).
fn build_previews(group: &Group, titles: &[String]) -> Vec<TabPreview> {
    group
        .tabs
        .iter()
        .enumerate()
        .map(|(i, tab)| TabPreview {
            title: titles.get(i).cloned().unwrap_or_default(),
            subtitle: tab
                .path
                .as_deref()
                .map(offtab_core::model::location_label)
                .unwrap_or_default(),
            source: (group.active != Some(i)).then_some(tab.hwnd),
        })
        .collect()
}

/// The cursor's offset from `frame`'s window corner, leaving the window where it is.
fn grab_where_it_is(frame: &Frame, x: i32, y: i32) -> Option<(i32, i32)> {
    let wr = win::window::get_rect(frame.hwnd())?;
    Some((x - wr.left, y - wr.top))
}

/// Moves `frame` so the cursor at `(x, y)` holds its first tab, like a tab Chrome tears off,
/// and returns the cursor's offset from the window corner.
fn grab_at_first_tab(frame: &Frame, x: i32, y: i32) -> Option<(i32, i32)> {
    let client = frame.rect()?;
    let wr = win::window::get_rect(frame.hwnd())?;
    let dpi = frame.dpi();
    let tab_x = client.left + layout::scale(70, dpi).min(client.width() / 2);
    let tab_y = client.top + layout::scale(STRIP_HEIGHT_DIP, dpi) / 2;
    let (left, top) = (wr.left + x - tab_x, wr.top + y - tab_y);
    win::window::move_async(frame.hwnd(), left, top);
    Some((x - left, y - top))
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

/// A group frame rect for `rect`: on a monitor, and at least big enough for a usable strip
/// and document.
fn fit_group_rect(rect: Rect, monitors: &[Rect], dpi: u32) -> Rect {
    let mut r = layout::clamp_to_monitors(rect, monitors);
    let min_w = layout::scale(480, dpi);
    let min_h = layout::scale(STRIP_HEIGHT_DIP + 240, dpi);
    if r.width() < min_w {
        r.right = r.left + min_w;
    }
    if r.height() < min_h {
        r.bottom = r.top + min_h;
    }
    layout::clamp_to_monitors(r, monitors)
}

#[cfg(test)]
mod tests {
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
}
