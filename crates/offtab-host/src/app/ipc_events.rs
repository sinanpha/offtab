//! Messages from the add-ins over the named pipe.

use super::*;

impl App {
    /// Handles a message or lifecycle notification from `ipc::IpcServer` (add-in DLL).
    pub fn handle_ipc_event(&mut self, ev: IpcEvent) {
        match ev {
            IpcEvent::Client(ClientMsg::Hello { pid, .. }) => {
                *self.connected_clients.entry(pid).or_default() += 1;
                self.ever_had_ipc_client = true;
                self.update_watched_hwnds();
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
                self.update_watched_hwnds();
            }
            IpcEvent::ProcessExited { pid, .. } => {
                self.connected_clients.remove(&pid);
                self.prune_closed_tabs();
                self.update_watched_hwnds();
            }
        }
    }
}
