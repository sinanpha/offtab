use std::collections::BTreeMap;
use std::ffi::c_void;

use offtab_core::app::AppKind;
use offtab_core::filter;
use offtab_core::layout::{self, STRIP_HEIGHT_DIP};
use offtab_core::model::{Model, TabState};
use offtab_core::state::{self, PersistedState};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::HWND;
use windows::Win32::UI::Shell::ShellExecuteW;
use windows::Win32::UI::WindowsAndMessaging::{
    IsZoomed, ShowWindow, SW_MAXIMIZE, SW_MINIMIZE, SW_RESTORE, SW_SHOWNORMAL,
};

use crate::adopt;
use crate::frame::{Frame, FrameMsg};
use crate::paths;
use crate::win;

/// Connects `offtab_core::model::Model` with live `Frame` windows and Office document windows.
pub struct App {
    model: Model,
    frames: BTreeMap<AppKind, Frame>,
    persisted: PersistedState,
    sandbox_only: bool,
}

impl App {
    pub fn new(sandbox_only: bool, persisted: PersistedState) -> Self {
        Self {
            model: Model::new(),
            frames: BTreeMap::new(),
            persisted,
            sandbox_only,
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
            let frame = Frame::create(app)?;
            let dpi = frame.dpi();

            let raw_rect = self
                .persisted
                .groups
                .get(&app)
                .map(|g| g.rect)
                .unwrap_or_else(|| win::window::get_restore_rect(windows[0].0));
            let mut group_rect = layout::clamp_to_monitors(raw_rect, &monitors);
            let min_w = layout::scale(480, dpi);
            let min_h = layout::scale(STRIP_HEIGHT_DIP + 240, dpi);
            if group_rect.width() < min_w {
                group_rect.right = group_rect.left + min_w;
            }
            if group_rect.height() < min_h {
                group_rect.bottom = group_rect.top + min_h;
            }
            group_rect = layout::clamp_to_monitors(group_rect, &monitors);
            frame.set_geometry(group_rect);

            let mut adopted_in_app = 0usize;
            for (hwnd, matched_path) in windows {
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
                frame.show();
                self.frames.insert(app, frame);
                self.sync_group(app);
                adopted_total += adopted_in_app;
            }
        }

        Ok(adopted_total)
    }

    pub fn has_frames(&self) -> bool {
        !self.frames.is_empty()
    }

    /// Drains queued `FrameMsg`s from every live frame, prunes any tabs whose Office
    /// window has closed, and dispatches user actions. Returns `false` when no frames remain.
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
        self.has_frames()
    }

    /// Removes tabs whose Office `HWND` is no longer a valid window, clears their orphan
    /// records from `state.json`, and drops any app frame whose group became empty.
    pub fn prune_closed_tabs(&mut self) {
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
            if self.model.group(app).is_none() {
                self.frames.remove(&app);
            } else {
                self.sync_group(app);
            }
        }
    }

    /// Handles a user interaction from one app's tab strip frame.
    pub fn handle(&mut self, app: AppKind, msg: FrameMsg) {
        match msg {
            FrameMsg::SelectTab(index) => {
                let target = self
                    .model
                    .group(app)
                    .and_then(|g| g.tabs.get(index))
                    .map(|t| t.hwnd);
                if let Some(hwnd) = target {
                    if self.model.activate(hwnd) {
                        self.sync_group(app);
                    }
                }
            }
            FrameMsg::CloseTab(index) => {
                // Never remove the tab from `Model` here: Office may show "Save changes?"
                // and the user may click Cancel. Removal happens on EVENT_OBJECT_DESTROY.
                let target = self.model.group(app).and_then(|g| {
                    let tab = g.tabs.get(index)?;
                    Some((tab.hwnd, tab.state, g.active != Some(index)))
                });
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
        }
    }

    /// Synchronizes an app's frame and Office windows with `Model`:
    /// shows, positions and foregrounds the active tab first, hides other `Attached` tabs
    /// (leaving `Detached` windows untouched), and repaints the tab strip.
    pub fn sync_group(&mut self, app: AppKind) {
        let Some(frame) = self.frames.get(&app) else {
            return;
        };
        let Some(group) = self.model.group(app) else {
            return;
        };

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

        let titles = self.model.display_titles(app);
        let group_rect = frame.rect();
        let dpi = frame.dpi();

        frame.set_tabs(titles, active_idx);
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
        let hwnds: Vec<isize> = self
            .model
            .group(app)
            .map(|g| g.tabs.iter().map(|t| t.hwnd).collect())
            .unwrap_or_default();
        for hwnd in hwnds {
            if let Some(tab) = self.model.remove(hwnd) {
                if tab.state == TabState::Attached {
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
}
