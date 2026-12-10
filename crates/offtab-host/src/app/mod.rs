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
mod adoption;
mod closing;
mod drag;
mod ipc_events;
mod slideshow;
mod window_events;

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

    pub(super) fn update_watched_hwnds(&self) {
        let mut hwnds: Vec<isize> = self
            .model
            .group_ids()
            .into_iter()
            .flat_map(|gid| self.group_hwnds(gid))
            .collect();
        hwnds.extend(self.ppt_slideshow_windows.iter().copied());
        let mut pids: BTreeSet<u32> = self.connected_clients.keys().copied().collect();
        pids.extend(
            hwnds
                .iter()
                .map(|&raw| win::window::process_id(HWND(raw as *mut c_void))),
        );
        crate::watch::set_tracked_hwnds(hwnds);
        crate::watch::set_watched_processes(pids);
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

    fn com_hints(&self, app: AppKind) -> Vec<isize> {
        self.model
            .groups_of(app)
            .into_iter()
            .flat_map(|gid| self.group_hwnds(gid))
            .collect()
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
mod tests;
