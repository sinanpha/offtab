use std::collections::{BTreeMap, BTreeSet};
use std::ffi::c_void;

use offtab_core::app::AppKind;
use offtab_core::filter;
use offtab_core::ipc::ClientMsg;
use offtab_core::layout::{self, STRIP_HEIGHT_DIP};
use offtab_core::model::{Group, Model, Tab, TabState};
use offtab_core::state::{self, PersistedState};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::HWND;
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
            let (group_rect, dpi) = match self.frames.get(&app) {
                Some(f) => (f.rect().unwrap_or_default(), f.dpi()),
                None => continue,
            };

            let mut adopted_in_app = 0usize;
            for (hwnd, matched_path) in to_attach {
                match adopt::adopt(hwnd, app, group_rect, dpi, &mut self.persisted) {
                    Ok(mut tab) => {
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
                if let Some(frame) = self.frames.get(&app) {
                    frame.show();
                }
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
        let tab = Tab {
            hwnd: hwnd.0 as isize,
            title: win::window::window_text(hwnd),
            path,
            original: win::window::get_styles(hwnd),
            original_rect: win::window::get_restore_rect(hwnd),
            state: TabState::Detached,
        };
        self.model.add(app, tab);
    }

    fn ensure_frame(
        &mut self,
        app: AppKind,
        seed_hwnd: HWND,
        monitors: &[layout::Rect],
    ) -> windows::core::Result<()> {
        if self.frames.contains_key(&app) {
            return Ok(());
        }
        let frame = Frame::create(app)?;
        let dpi = frame.dpi();

        let raw_rect = self
            .persisted
            .groups
            .get(&app)
            .map(|g| g.rect)
            .unwrap_or_else(|| win::window::get_restore_rect(seed_hwnd));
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
        self.frames.insert(app, frame);
        Ok(())
    }

    /// Handles a `WatchEvent` delivered by `watch::install` on the UI thread.
    pub fn handle_watch_event(&mut self, ev: WatchEvent) {
        match ev {
            WatchEvent::Appeared(hwnd) => self.on_window_appeared(hwnd),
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
        // Already tracked: refresh title (e.g. Save As rename) without duplicating (R18).
        if let Some(app) = self.model.app_of(raw) {
            if !win::window::is_window(hwnd) {
                return;
            }
            let new_title = win::window::window_text(hwnd);
            if !new_title.trim().is_empty() {
                let mut changed = false;
                if let Some(group) = self.model.group_mut(app) {
                    if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == raw) {
                        if tab.title != new_title {
                            tab.title = new_title;
                            changed = true;
                        }
                    }
                }
                if changed {
                    self.sync_group(app);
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
        let (group_rect, dpi) = match self.frames.get(&app) {
            Some(f) => (f.rect().unwrap_or_default(), f.dpi()),
            None => return,
        };

        match adopt::adopt(hwnd, app, group_rect, dpi, &mut self.persisted) {
            Ok(mut tab) => {
                tab.path = matched_path;
                self.model.add(app, tab);
                // Spec §7.2: newly opened document becomes the active tab.
                self.model.activate(raw);
                if created_new {
                    if let Some(frame) = self.frames.get(&app) {
                        frame.show();
                    }
                }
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
        let before = self.persisted.orphans.len();
        self.persisted.orphans.retain(|o| o.hwnd != raw);
        if self.persisted.orphans.len() != before {
            if let Err(e) = state::save(&paths::state_file(), &self.persisted) {
                eprintln!("không lưu được trạng thái sau khi gỡ cửa sổ đã đóng ({e})");
            }
        }
        if self.model.group(app).is_none() || self.model.attached(app).next().is_none() {
            self.frames.remove(&app);
        } else {
            self.sync_group(app);
        }
    }

    fn on_foreground(&mut self, hwnd: HWND) {
        if self.note_possible_slideshow_window(hwnd) {
            return;
        }
        self.reconcile_ppt_slideshow();

        if self.frames.values().any(|f| f.hwnd() == hwnd) {
            return;
        }
        if let Some((app, owner_hwnd)) = self.find_managed_owner(hwnd) {
            if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
                return;
            }
            let needs_switch = self
                .model
                .group(app)
                .and_then(|g| g.active.and_then(|i| g.tabs.get(i)))
                .map(|t| t.hwnd != owner_hwnd.0 as isize)
                .unwrap_or(true);
            if needs_switch && self.model.activate(owner_hwnd.0 as isize) {
                self.sync_group(app);
            }
            if let Some(frame) = self.frames.get(&app) {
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
            if win::window::is_iconic(frame.hwnd()) {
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
            if !win::window::is_iconic(frame.hwnd()) {
                // SAFETY: live frame handle.
                let _ = unsafe { ShowWindow(frame.hwnd(), SW_MINIMIZE) };
            }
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
        if let Some(frame) = self.frames.get(&app) {
            if win::window::is_iconic(frame.hwnd()) {
                // SAFETY: live frame handle.
                let _ = unsafe { ShowWindow(frame.hwnd(), SW_RESTORE) };
            }
        }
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
        if win::window::is_iconic(frame.hwnd()) || win::window::is_iconic(hwnd) {
            return;
        }
        let Some(frame_rect) = frame.rect() else {
            return;
        };
        let expected = layout::document_rect(frame_rect, frame.dpi());
        // Only reposition if Office actually drifted away from `expected` (avoids feedback loop).
        if win::window::get_rect(hwnd) != Some(expected) {
            win::window::set_rect_top(hwnd, expected);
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
        for tab in &attached {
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
        let (group_rect, dpi) = match self.frames.get(&AppKind::PowerPoint) {
            Some(f) => (f.rect().unwrap_or_default(), f.dpi()),
            None => return,
        };

        for hwnd in live {
            let raw = hwnd.0 as isize;
            if let Ok(fresh) = adopt::adopt(
                hwnd,
                AppKind::PowerPoint,
                group_rect,
                dpi,
                &mut self.persisted,
            ) {
                if let Some(group) = self.model.group_mut(AppKind::PowerPoint) {
                    if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == raw) {
                        tab.title = fresh.title;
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
                if self.sandbox_only {
                    let sandbox_dir = paths::sandbox_dir().to_string_lossy().into_owned();
                    let ok = path
                        .as_deref()
                        .is_some_and(|p| filter::is_path_in_sandbox(p, &sandbox_dir));
                    if !ok {
                        return;
                    }
                }

                // Already tracked: enrich with exact title & path from Office object model.
                if let Some(existing_app) = self.model.app_of(raw) {
                    if let Some(group) = self.model.group_mut(existing_app) {
                        if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == raw) {
                            if !title.trim().is_empty() {
                                tab.title = title;
                            }
                            if path.is_some() {
                                tab.path = path;
                            }
                        }
                    }
                    self.sync_group(existing_app);
                    return;
                }

                if path
                    .as_deref()
                    .is_some_and(|p| contains_detached_path(&self.persisted.detached_paths, p))
                {
                    self.add_detached_window(app, hwnd, path);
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
                let (group_rect, dpi) = match self.frames.get(&app) {
                    Some(f) => (f.rect().unwrap_or_default(), f.dpi()),
                    None => return,
                };

                match adopt::adopt(hwnd, app, group_rect, dpi, &mut self.persisted) {
                    Ok(mut tab) => {
                        if !title.trim().is_empty() {
                            tab.title = title;
                        }
                        tab.path = path;
                        self.model.add(app, tab);
                        self.model.activate(raw);
                        if created_new {
                            if let Some(frame) = self.frames.get(&app) {
                                frame.show();
                            }
                        }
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
                if let Some(app) = self.model.app_of(raw) {
                    let mut changed = false;
                    if let Some(group) = self.model.group_mut(app) {
                        if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == raw) {
                            if !title.trim().is_empty() && tab.title != title {
                                tab.title = title;
                                changed = true;
                            }
                            if path.is_some() && tab.path != path {
                                tab.path = path;
                                changed = true;
                            }
                        }
                    }
                    if changed {
                        self.sync_group(app);
                    }
                }
            }
            IpcEvent::Client(ClientMsg::WindowActivated { hwnd: raw }) => {
                if let Some(app) = self.model.app_of(raw) {
                    if app == AppKind::PowerPoint && self.ppt_slideshow_suspended {
                        return;
                    }
                    if self.model.activate(raw) {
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
        !self.frames.is_empty() || !self.model.apps().is_empty()
    }

    /// Drains queued `FrameMsg`s from every live frame, prunes any tabs whose Office
    /// window has closed, and dispatches user actions. Returns `false` when no tracked
    /// windows or frames remain.
    pub fn poll_frames(&mut self) -> bool {
        self.prune_closed_tabs();
        let pending: Vec<(AppKind, Vec<FrameMsg>)> = self
            .frames
            .iter()
            .map(|(&app, frame)| (app, frame.drain_msgs()))
            .collect();
        for (app, msgs) in pending {
            for msg in msgs {
                self.handle(app, msg);
            }
        }
        self.prune_closed_tabs();
        self.has_active_work()
    }

    /// Removes tabs whose Office `HWND` is no longer a valid window, clears their orphan
    /// records from `state.json`, and drops any app frame whose group became empty.
    pub fn prune_closed_tabs(&mut self) {
        self.reconcile_ppt_slideshow();
        let mut orphans_changed = false;
        let mut modified_apps = Vec::new();

        for app in self.model.apps() {
            let dead: Vec<isize> = self
                .model
                .group(app)
                .map(|g| {
                    g.tabs
                        .iter()
                        .filter(|t| !win::window::is_window(HWND(t.hwnd as *mut c_void)))
                        .map(|t| t.hwnd)
                        .collect()
                })
                .unwrap_or_default();
            if dead.is_empty() {
                continue;
            }
            for hwnd in dead {
                self.model.remove(hwnd);
                let before = self.persisted.orphans.len();
                self.persisted.orphans.retain(|o| o.hwnd != hwnd);
                if self.persisted.orphans.len() != before {
                    orphans_changed = true;
                }
            }
            modified_apps.push(app);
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
                    .map(|(_, t)| t.hwnd);
                if let Some(hwnd) = target {
                    if self.model.activate(hwnd) {
                        self.sync_group(app);
                    }
                }
            }
            FrameMsg::CloseTab(visual_index) => {
                // Never remove the tab from `Model` here: Office may show "Save changes?"
                // and the user may click Cancel. Removal happens on EVENT_OBJECT_DESTROY.
                let active_idx = self.model.group(app).and_then(|g| g.active);
                let target = self
                    .tab_at_visual_index(app, visual_index)
                    .map(|(model_idx, tab)| (tab.hwnd, tab.state, active_idx != Some(model_idx)));
                if let Some((raw_hwnd, state, is_inactive)) = target {
                    if state == TabState::Attached && is_inactive && self.model.activate(raw_hwnd) {
                        // Make an inactive tab visible before WM_CLOSE so any save prompt
                        // is visibly anchored to the right document.
                        self.sync_group(app);
                    }
                    adopt::request_close(HWND(raw_hwnd as *mut c_void));
                }
            }
            FrameMsg::NewTab => {
                spawn_new_document(app);
            }
            FrameMsg::Minimize => {
                if let Some(frame) = self.frames.get(&app) {
                    // SAFETY: live frame handle.
                    let _ = unsafe { ShowWindow(frame.hwnd(), SW_MINIMIZE) };
                }
            }
            FrameMsg::ToggleMaximize => {
                if let Some(frame) = self.frames.get(&app) {
                    // SAFETY: live frame handle.
                    let cmd = if unsafe { IsZoomed(frame.hwnd()).as_bool() } {
                        SW_RESTORE
                    } else {
                        SW_MAXIMIZE
                    };
                    let _ = unsafe { ShowWindow(frame.hwnd(), cmd) };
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
                for (raw_hwnd, state) in tabs {
                    let hwnd = HWND(raw_hwnd as *mut c_void);
                    if !win::window::is_window(hwnd) {
                        continue;
                    }
                    if state == TabState::Attached {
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
        let (group_rect, dpi) = match self.frames.get(&app) {
            Some(f) => (f.rect().unwrap_or_default(), f.dpi()),
            None => return,
        };

        match adopt::adopt(hwnd, app, group_rect, dpi, &mut self.persisted) {
            Ok(fresh) => {
                // Capture the window's latest standalone style & rect before reattaching.
                if let Some(group) = self.model.group_mut(app) {
                    if let Some(tab) = group.tabs.iter_mut().find(|t| t.hwnd == raw_hwnd) {
                        tab.title = fresh.title;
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
                if created_new {
                    if let Some(frame) = self.frames.get(&app) {
                        frame.show();
                    }
                }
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
        let inactive_attached: Vec<HWND> = group
            .tabs
            .iter()
            .enumerate()
            .filter(|(i, t)| t.state == TabState::Attached && Some(*i) != active_idx)
            .map(|(_, t)| HWND(t.hwnd as *mut c_void))
            .collect();

        let group_rect = frame.rect();
        let dpi = frame.dpi();

        frame.set_tabs_with_states(titles, detached, visual_active);
        frame.set_active_doc(active_hwnd);

        // Show & position the active tab BEFORE hiding the previous tab to avoid flicker.
        if let (Some(doc), Some(rect)) = (active_hwnd, group_rect) {
            adopt::activate_tab(doc, rect, dpi);
        }
        for h in inactive_attached {
            adopt::hide_tab(h);
        }
        frame.redraw();
    }

    /// Releases every adopted Office window in `app`'s group and destroys its frame.
    pub fn release_group(&mut self, app: AppKind) {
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
                if tab.state == TabState::Attached && !already_released_for_slideshow {
                    adopt::release(&tab, &mut self.persisted);
                }
            }
        }
        self.frames.remove(&app);
    }

    /// Releases every adopted Office window across all apps.
    pub fn release_all(&mut self) {
        for app in self.model.apps() {
            self.release_group(app);
        }
    }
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

fn spawn_new_document(app: AppKind) {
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
        assert_eq!(tab.title, "Final.docx - Word");
        assert_eq!(tab.path.as_deref(), Some(r"C:\Work\Final.docx"));
    }
}
