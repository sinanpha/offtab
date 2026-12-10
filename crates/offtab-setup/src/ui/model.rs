//! Máy trạng thái của giao diện: sự kiện vào, lệnh ra. Thuần, không gọi Win32.

use crate::cli::GuiStart;
use crate::install::Stage;
use crate::machine::{choose_page, MachineState, Page};
use crate::registry::{AddinLoad, OfficeApp};

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Screen {
    Install,
    Installing(Stage),
    InstallFailed(String),
    InstallDone,
    Control,
    Working,
    Confirm,
    Uninstalling,
    Uninstalled { leftovers: usize },
    Error(String),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Target {
    Install,
    Retry,
    Done,
    Update,
    Master,
    App(OfficeApp),
    Strip,
    Uninstall,
    ConfirmUninstall,
    CancelUninstall,
    Close,
    Minimize,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum KeyIntent {
    Next,
    Prev,
    Activate,
    Escape,
}

#[derive(Debug, Clone)]
pub enum UiEvent {
    Click(Target),
    Key(KeyIntent),
    Progress(Stage),
    InstallFinished(Result<(), String>),
    JobFinished(Result<(), String>),
    UninstallFinished(usize),
    StateRefreshed(MachineState),
    Activated,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Command {
    Install,
    SetMaster(bool),
    SetApp(OfficeApp, bool),
    SetStrip(bool),
    Uninstall,
    Refresh,
    Quit,
    Minimize,
}

#[derive(Clone)]
pub struct Model {
    pub screen: Screen,
    pub state: MachineState,
    pub focus: Option<Target>,
    own_version: String,
    payload_ok: bool,
    /// App đã gạt trong phiên này: Office đang mở chỉ đổi khi mở lại app đó.
    pending: [bool; 3],
    /// Vừa bật công tắc tổng trong phiên này.
    master_hint: bool,
    /// Việc bật/tắt đã xong, đang chờ trạng thái mới trước khi về trang Điều khiển.
    awaiting_refresh: bool,
    /// Lần cài gần nhất bắt đầu từ nút Cập nhật.
    updating: bool,
}

impl Model {
    /// `payload_ok`: exe này mang đủ payload để cài (build không payload thì `false`).
    pub fn new(state: MachineState, own_version: &str, start: GuiStart, payload_ok: bool) -> Model {
        let installed = state.installed.is_some();
        let screen = match start {
            GuiStart::Auto => match choose_page(&state, own_version) {
                Page::Install { .. } => Screen::Install,
                Page::Control { .. } => Screen::Control,
            },
            GuiStart::Install => Screen::Install,
            GuiStart::UninstallConfirm if installed => Screen::Confirm,
            GuiStart::UninstallConfirm => Screen::Install,
        };
        Model {
            screen,
            state,
            focus: None,
            own_version: own_version.to_string(),
            payload_ok,
            pending: [false; 3],
            master_hint: false,
            awaiting_refresh: false,
            updating: false,
        }
    }

    /// Màn "đã xong" vừa rồi là sau một lần Cập nhật (không phải cài mới).
    pub fn finished_update(&self) -> bool {
        self.updating
    }

    pub fn busy(&self) -> bool {
        matches!(
            self.screen,
            Screen::Installing(_) | Screen::Working | Screen::Uninstalling
        )
    }

    /// Phiên bản mới hơn bản đã cài, chỉ khi trang Điều khiển có dải cập nhật
    /// (và exe này mang payload để cập nhật).
    pub fn update_to(&self) -> Option<String> {
        if !self.payload_ok {
            return None;
        }
        match choose_page(&self.state, &self.own_version) {
            Page::Control { update_to } => update_to,
            Page::Install { .. } => None,
        }
    }

    pub fn can_install(&self) -> bool {
        self.payload_ok && self.state.office.is_ok()
    }

    pub fn payload_ok(&self) -> bool {
        self.payload_ok
    }

    /// Công tắc của `app` đã gạt trong phiên này (cần mở lại app để có hiệu lực).
    pub fn app_pending(&self, app: OfficeApp) -> bool {
        self.pending[app.index()]
    }

    /// Công tắc tổng vừa được bật trong phiên này.
    pub fn master_hint(&self) -> bool {
        self.master_hint
    }

    pub fn master_on(&self) -> bool {
        self.state.installed.as_ref().is_some_and(|i| i.master)
    }

    /// Công tắc "xoá thông tin cá nhân khi lưu".
    pub fn strip_on(&self) -> bool {
        self.state.installed.as_ref().is_some_and(|i| i.strip)
    }

    /// Các app có dòng trên trang Điều khiển (bỏ app không có add-in).
    pub fn app_rows(&self) -> Vec<OfficeApp> {
        let Some(inst) = &self.state.installed else {
            return Vec::new();
        };
        OfficeApp::ALL
            .into_iter()
            .filter(|a| match &self.state.office {
                Ok(o) => o.apps.contains(a),
                Err(_) => true,
            })
            .filter(|a| inst.apps[a.index()] != AddinLoad::Missing)
            .collect()
    }

    /// Vị trí công tắc của app: theo thực tế khi tổng bật, theo lựa chọn đã nhớ khi tổng tắt.
    pub fn app_on(&self, app: OfficeApp) -> bool {
        match &self.state.installed {
            Some(i) if i.master => i.apps[app.index()] == AddinLoad::On,
            Some(i) => i.choices[app.index()],
            None => false,
        }
    }

    /// Thứ tự Tab (nút ─/✕ của thanh tiêu đề không nằm trong vòng Tab).
    pub fn targets(&self) -> Vec<Target> {
        match &self.screen {
            Screen::Install => {
                if self.can_install() {
                    vec![Target::Install]
                } else {
                    vec![]
                }
            }
            Screen::InstallFailed(_) => vec![Target::Retry],
            Screen::InstallDone | Screen::Error(_) | Screen::Uninstalled { .. } => {
                vec![Target::Done]
            }
            Screen::Control => {
                let mut v = Vec::new();
                if self.update_to().is_some() {
                    v.push(Target::Update);
                }
                v.push(Target::Master);
                if self.master_on() {
                    v.extend(self.app_rows().into_iter().map(Target::App));
                    v.push(Target::Strip);
                }
                v.push(Target::Uninstall);
                v
            }
            Screen::Confirm => vec![Target::ConfirmUninstall, Target::CancelUninstall],
            Screen::Installing(_) | Screen::Working | Screen::Uninstalling => vec![],
        }
    }

    pub fn handle(&mut self, ev: UiEvent) -> Vec<Command> {
        let before = self.screen.clone();
        let cmds = self.dispatch(ev);
        if self.screen != before || self.focus.is_some_and(|f| !self.targets().contains(&f)) {
            self.focus = None;
        }
        cmds
    }

    fn dispatch(&mut self, ev: UiEvent) -> Vec<Command> {
        match ev {
            UiEvent::Click(Target::Minimize) => vec![Command::Minimize],
            UiEvent::Click(_) | UiEvent::Key(_) | UiEvent::Activated if self.busy() => vec![],
            UiEvent::Click(t) => self.click(t),
            UiEvent::Key(k) => self.key(k),
            UiEvent::Activated => vec![Command::Refresh],
            UiEvent::Progress(stage) => {
                if matches!(self.screen, Screen::Installing(_)) {
                    self.screen = Screen::Installing(stage);
                }
                vec![]
            }
            UiEvent::InstallFinished(r) => {
                if !matches!(self.screen, Screen::Installing(_)) {
                    return vec![];
                }
                match r {
                    Ok(()) => {
                        self.screen = Screen::InstallDone;
                        vec![Command::Refresh]
                    }
                    Err(e) => {
                        self.screen = Screen::InstallFailed(e);
                        vec![]
                    }
                }
            }
            UiEvent::JobFinished(r) => {
                if self.screen != Screen::Working {
                    return vec![];
                }
                // Ok: ở lại "đang áp dụng" tới khi có trạng thái mới, để công tắc không nháy về cũ.
                match r {
                    Ok(()) => self.awaiting_refresh = true,
                    Err(e) => self.screen = Screen::Error(e),
                }
                vec![Command::Refresh]
            }
            UiEvent::UninstallFinished(n) => {
                if self.screen == Screen::Uninstalling {
                    self.screen = Screen::Uninstalled { leftovers: n };
                }
                vec![]
            }
            UiEvent::StateRefreshed(s) => {
                self.state = s;
                if self.awaiting_refresh && self.screen == Screen::Working {
                    self.screen = Screen::Control;
                }
                self.awaiting_refresh = false;
                if self.screen == Screen::Control && self.state.installed.is_none() {
                    self.screen = Screen::Install;
                }
                vec![]
            }
        }
    }

    fn start_install(&mut self, updating: bool) -> Vec<Command> {
        self.updating = updating;
        self.screen = Screen::Installing(Stage::Copying);
        vec![Command::Install]
    }

    fn click(&mut self, t: Target) -> Vec<Command> {
        let installed = self.state.installed.is_some();
        let master = self.master_on();
        match (t, &self.screen) {
            (Target::Close, _) | (Target::Done, Screen::Uninstalled { .. }) => {
                vec![Command::Quit]
            }
            (Target::Install, Screen::Install) if self.can_install() => self.start_install(false),
            (Target::Update, Screen::Control) if self.update_to().is_some() => {
                self.start_install(true)
            }
            (Target::Retry, Screen::InstallFailed(_)) => self.start_install(self.updating),
            (Target::Done, Screen::InstallDone | Screen::Error(_)) => {
                self.screen = Screen::Control;
                vec![]
            }
            (Target::Master, Screen::Control) if installed => {
                self.screen = Screen::Working;
                self.master_hint = !master;
                vec![Command::SetMaster(!master)]
            }
            (Target::App(a), Screen::Control) if master && self.app_rows().contains(&a) => {
                let flip = !self.app_on(a);
                self.screen = Screen::Working;
                self.pending[a.index()] = true;
                vec![Command::SetApp(a, flip)]
            }
            // Add-in làm việc này nên chỉ có tác dụng khi OffTab đang bật.
            (Target::Strip, Screen::Control) if master => {
                self.screen = Screen::Working;
                vec![Command::SetStrip(!self.strip_on())]
            }
            (Target::Uninstall, Screen::Control) => {
                self.screen = Screen::Confirm;
                vec![]
            }
            (Target::ConfirmUninstall, Screen::Confirm) => {
                self.screen = Screen::Uninstalling;
                vec![Command::Uninstall]
            }
            (Target::CancelUninstall, Screen::Confirm) => {
                self.screen = Screen::Control;
                vec![]
            }
            _ => vec![],
        }
    }

    fn key(&mut self, k: KeyIntent) -> Vec<Command> {
        let order = self.targets();
        let n = order.len();
        let pos = self.focus.and_then(|f| order.iter().position(|t| *t == f));
        match k {
            KeyIntent::Next if n > 0 => {
                self.focus = Some(order[pos.map_or(0, |i| (i + 1) % n)]);
                vec![]
            }
            KeyIntent::Prev if n > 0 => {
                self.focus = Some(order[pos.map_or(n - 1, |i| (i + n - 1) % n)]);
                vec![]
            }
            KeyIntent::Activate => match self.focus {
                Some(t) => self.click(t),
                None => vec![],
            },
            KeyIntent::Escape if self.screen == Screen::Confirm => {
                self.screen = Screen::Control;
                vec![]
            }
            _ => vec![],
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::install::Stage;
    use crate::registry::{AddinLoad, OfficeApp};
    use crate::ui::fixtures::*;

    fn model(state: crate::machine::MachineState, start: GuiStart) -> Model {
        Model::new(state, OWN, start, true)
    }

    #[test]
    fn fresh_machine_opens_install_then_done_then_control() {
        let mut m = model(fresh(), GuiStart::Auto);
        assert_eq!(m.screen, Screen::Install);
        assert_eq!(m.targets(), vec![Target::Install]);
        assert_eq!(
            m.handle(UiEvent::Click(Target::Install)),
            vec![Command::Install]
        );
        assert_eq!(m.screen, Screen::Installing(Stage::Copying));
        assert!(m.busy());
        m.handle(UiEvent::Progress(Stage::Registering));
        assert_eq!(m.screen, Screen::Installing(Stage::Registering));
        assert_eq!(
            m.handle(UiEvent::InstallFinished(Ok(()))),
            vec![Command::Refresh]
        );
        assert_eq!(m.screen, Screen::InstallDone);
        m.handle(UiEvent::StateRefreshed(installed("0.2.0", true, all_on())));
        assert_eq!(m.screen, Screen::InstallDone);
        assert!(m.handle(UiEvent::Click(Target::Done)).is_empty());
        assert_eq!(m.screen, Screen::Control);
    }

    #[test]
    fn install_failure_offers_retry() {
        let mut m = model(fresh(), GuiStart::Install);
        m.handle(UiEvent::Click(Target::Install));
        m.handle(UiEvent::InstallFinished(Err("boom".into())));
        assert_eq!(m.screen, Screen::InstallFailed("boom".into()));
        assert_eq!(m.targets(), vec![Target::Retry]);
        assert_eq!(
            m.handle(UiEvent::Click(Target::Retry)),
            vec![Command::Install]
        );
        assert_eq!(m.screen, Screen::Installing(Stage::Copying));
    }

    #[test]
    fn install_is_unavailable_without_office_or_payload() {
        let m = model(no_office(), GuiStart::Auto);
        assert_eq!(m.screen, Screen::Install);
        assert!(m.targets().is_empty());
        let mut m = Model::new(fresh(), OWN, GuiStart::Auto, false);
        assert!(m.targets().is_empty());
        assert!(m.handle(UiEvent::Click(Target::Install)).is_empty());
        assert_eq!(m.screen, Screen::Install);
    }

    #[test]
    fn older_install_shows_update_and_update_runs_install() {
        let mut m = model(installed("0.1.0", true, all_on()), GuiStart::Auto);
        assert_eq!(m.screen, Screen::Control);
        assert_eq!(m.targets()[0], Target::Update);
        assert_eq!(
            m.handle(UiEvent::Click(Target::Update)),
            vec![Command::Install]
        );
        assert_eq!(m.screen, Screen::Installing(Stage::Copying));
        let m2 = model(installed("0.2.0", true, all_on()), GuiStart::Auto);
        assert!(!m2.targets().contains(&Target::Update));
    }

    #[test]
    fn update_needs_the_payload() {
        let mut m = Model::new(
            installed("0.1.0", true, all_on()),
            OWN,
            GuiStart::Auto,
            false,
        );
        assert_eq!(m.screen, Screen::Control);
        assert_eq!(m.update_to(), None);
        assert!(!m.targets().contains(&Target::Update));
        assert!(m.handle(UiEvent::Click(Target::Update)).is_empty());
        assert_eq!(m.screen, Screen::Control);
    }

    #[test]
    fn toggles_leave_a_reopen_hint_for_the_session() {
        let mut m = model(installed("0.2.0", true, all_on()), GuiStart::Auto);
        assert!(!m.app_pending(OfficeApp::Word));
        m.handle(UiEvent::Click(Target::App(OfficeApp::Word)));
        m.handle(UiEvent::JobFinished(Ok(())));
        m.handle(UiEvent::StateRefreshed(installed("0.2.0", true, all_on())));
        assert!(m.app_pending(OfficeApp::Word));
        assert!(!m.app_pending(OfficeApp::Excel));
        assert!(!m.master_hint());

        let mut m = model(
            installed("0.2.0", false, [AddinLoad::Off; 3]),
            GuiStart::Auto,
        );
        m.handle(UiEvent::Click(Target::Master));
        m.handle(UiEvent::JobFinished(Ok(())));
        assert!(m.master_hint());
        m.handle(UiEvent::StateRefreshed(installed("0.2.0", true, all_on())));
        m.handle(UiEvent::Click(Target::Master));
        assert!(!m.master_hint());
    }

    #[test]
    fn master_off_sends_set_master_false_and_refreshes_after() {
        let mut m = model(installed("0.2.0", true, all_on()), GuiStart::Auto);
        assert_eq!(
            m.handle(UiEvent::Click(Target::Master)),
            vec![Command::SetMaster(false)]
        );
        assert_eq!(m.screen, Screen::Working);
        assert_eq!(
            m.handle(UiEvent::JobFinished(Ok(()))),
            vec![Command::Refresh]
        );
        // Chưa có trạng thái mới thì chưa về Control (tránh nháy trạng thái cũ).
        assert_eq!(m.screen, Screen::Working);
        assert!(m.busy());
        assert!(m.handle(UiEvent::Click(Target::Master)).is_empty());
        m.handle(UiEvent::StateRefreshed(installed(
            "0.2.0",
            false,
            [AddinLoad::Off; 3],
        )));
        assert_eq!(m.screen, Screen::Control);
        assert!(!m.master_on());
    }

    #[test]
    fn finish_text_knows_whether_it_was_an_update() {
        let mut m = model(installed("0.1.0", true, all_on()), GuiStart::Auto);
        m.handle(UiEvent::Click(Target::Update));
        m.handle(UiEvent::InstallFinished(Err("x".into())));
        m.handle(UiEvent::Click(Target::Retry));
        m.handle(UiEvent::InstallFinished(Ok(())));
        assert_eq!(m.screen, Screen::InstallDone);
        assert!(m.finished_update());

        let mut m = model(fresh(), GuiStart::Auto);
        m.handle(UiEvent::Click(Target::Install));
        m.handle(UiEvent::InstallFinished(Ok(())));
        assert!(!m.finished_update());
    }

    #[test]
    fn job_failure_shows_error_with_done_back_to_control() {
        let mut m = model(installed("0.2.0", true, all_on()), GuiStart::Auto);
        m.handle(UiEvent::Click(Target::Master));
        m.handle(UiEvent::JobFinished(Err("lỗi".into())));
        assert_eq!(m.screen, Screen::Error("lỗi".into()));
        assert_eq!(m.targets(), vec![Target::Done]);
        m.handle(UiEvent::Click(Target::Done));
        assert_eq!(m.screen, Screen::Control);
    }

    #[test]
    fn app_switch_flips_that_app_only_when_master_is_on() {
        let apps = [AddinLoad::On, AddinLoad::Off, AddinLoad::On];
        let mut m = model(installed("0.2.0", true, apps), GuiStart::Auto);
        assert_eq!(
            m.handle(UiEvent::Click(Target::App(OfficeApp::Excel))),
            vec![Command::SetApp(OfficeApp::Excel, true)]
        );
        let mut m = model(installed("0.2.0", true, apps), GuiStart::Auto);
        assert_eq!(
            m.handle(UiEvent::Click(Target::App(OfficeApp::Word))),
            vec![Command::SetApp(OfficeApp::Word, false)]
        );
    }

    #[test]
    fn strip_switch_flips_the_setting_only_when_master_is_on() {
        let mut m = model(installed("0.2.0", true, all_on()), GuiStart::Auto);
        assert!(m.targets().contains(&Target::Strip));
        assert!(!m.strip_on());
        assert_eq!(
            m.handle(UiEvent::Click(Target::Strip)),
            vec![Command::SetStrip(true)]
        );
        assert_eq!(m.screen, Screen::Working);
        let mut off = model(
            installed("0.2.0", false, [AddinLoad::Off; 3]),
            GuiStart::Auto,
        );
        assert!(!off.targets().contains(&Target::Strip));
        assert!(off.handle(UiEvent::Click(Target::Strip)).is_empty());
    }

    #[test]
    fn app_switch_is_ignored_while_master_is_off() {
        let mut m = model(
            installed("0.2.0", false, [AddinLoad::Off; 3]),
            GuiStart::Auto,
        );
        assert!(!m.targets().contains(&Target::App(OfficeApp::Word)));
        assert!(m
            .handle(UiEvent::Click(Target::App(OfficeApp::Word)))
            .is_empty());
        assert_eq!(m.screen, Screen::Control);
        // vị trí hiển thị theo lựa chọn đã nhớ khi tổng tắt
        assert!(m.app_on(OfficeApp::Word));
        assert!(!m.app_on(OfficeApp::PowerPoint));
    }

    #[test]
    fn missing_apps_are_hidden_and_office_apps_decide_the_rows() {
        let apps = [AddinLoad::On, AddinLoad::Missing, AddinLoad::On];
        let m = model(installed("0.2.0", true, apps), GuiStart::Auto);
        assert_eq!(m.app_rows(), vec![OfficeApp::Word, OfficeApp::PowerPoint]);
        let mut st = installed("0.2.0", true, all_on());
        st.office = office_ok(&[OfficeApp::Excel]);
        assert_eq!(
            model(st.clone(), GuiStart::Auto).app_rows(),
            vec![OfficeApp::Excel]
        );
        st.office = Err("không có".into());
        assert_eq!(
            model(st, GuiStart::Auto).app_rows(),
            OfficeApp::ALL.to_vec()
        );
    }

    #[test]
    fn input_is_ignored_while_working() {
        let mut m = model(installed("0.2.0", true, all_on()), GuiStart::Auto);
        m.handle(UiEvent::Click(Target::Master));
        assert_eq!(m.screen, Screen::Working);
        assert!(m
            .handle(UiEvent::Click(Target::App(OfficeApp::Word)))
            .is_empty());
        assert!(m.handle(UiEvent::Click(Target::Close)).is_empty());
        assert!(m.handle(UiEvent::Key(KeyIntent::Activate)).is_empty());
        assert!(m.handle(UiEvent::Activated).is_empty());
        assert_eq!(m.screen, Screen::Working);
        assert_eq!(
            m.handle(UiEvent::Click(Target::Minimize)),
            vec![Command::Minimize]
        );
    }

    #[test]
    fn close_quits_on_every_idle_screen() {
        for start in [GuiStart::Auto, GuiStart::UninstallConfirm] {
            let mut m = model(installed("0.2.0", true, all_on()), start);
            assert_eq!(m.handle(UiEvent::Click(Target::Close)), vec![Command::Quit]);
        }
        let mut m = model(fresh(), GuiStart::Auto);
        assert_eq!(m.handle(UiEvent::Click(Target::Close)), vec![Command::Quit]);
    }

    #[test]
    fn uninstall_needs_confirmation_and_escape_cancels() {
        let mut m = model(installed("0.2.0", true, all_on()), GuiStart::Auto);
        assert!(m.handle(UiEvent::Click(Target::Uninstall)).is_empty());
        assert_eq!(m.screen, Screen::Confirm);
        m.handle(UiEvent::Key(KeyIntent::Escape));
        assert_eq!(m.screen, Screen::Control);
        m.handle(UiEvent::Click(Target::Uninstall));
        m.handle(UiEvent::Click(Target::CancelUninstall));
        assert_eq!(m.screen, Screen::Control);
        m.handle(UiEvent::Click(Target::Uninstall));
        assert_eq!(
            m.handle(UiEvent::Click(Target::ConfirmUninstall)),
            vec![Command::Uninstall]
        );
        assert_eq!(m.screen, Screen::Uninstalling);
        assert!(m.busy());
        m.handle(UiEvent::UninstallFinished(2));
        assert_eq!(m.screen, Screen::Uninstalled { leftovers: 2 });
        // Nút "Đóng" ở chân trang là `Done` (khác ✕ của thanh tiêu đề), cũng thoát.
        assert_eq!(m.targets(), vec![Target::Done]);
        assert_eq!(
            m.clone().handle(UiEvent::Click(Target::Done)),
            vec![Command::Quit]
        );
        assert_eq!(m.handle(UiEvent::Click(Target::Close)), vec![Command::Quit]);
    }

    #[test]
    fn uninstall_flag_opens_the_confirmation() {
        let m = model(
            installed("0.2.0", true, all_on()),
            GuiStart::UninstallConfirm,
        );
        assert_eq!(m.screen, Screen::Confirm);
        let m = model(fresh(), GuiStart::UninstallConfirm);
        assert_eq!(m.screen, Screen::Install);
        let m = model(fresh(), GuiStart::Install);
        assert_eq!(m.screen, Screen::Install);
    }

    #[test]
    fn activation_refreshes_and_a_vanished_install_returns_to_install_page() {
        let mut m = model(installed("0.2.0", true, all_on()), GuiStart::Auto);
        assert_eq!(m.handle(UiEvent::Activated), vec![Command::Refresh]);
        m.handle(UiEvent::StateRefreshed(installed("0.2.0", false, all_on())));
        assert_eq!(m.screen, Screen::Control);
        m.handle(UiEvent::StateRefreshed(fresh()));
        assert_eq!(m.screen, Screen::Install);
    }

    #[test]
    fn tab_order_walks_every_control_and_wraps() {
        let mut m = model(installed("0.1.0", true, all_on()), GuiStart::Auto);
        let order = vec![
            Target::Update,
            Target::Master,
            Target::App(OfficeApp::Word),
            Target::App(OfficeApp::Excel),
            Target::App(OfficeApp::PowerPoint),
            Target::Strip,
            Target::Uninstall,
        ];
        assert_eq!(m.targets(), order);
        assert_eq!(m.focus, None);
        for t in &order {
            m.handle(UiEvent::Key(KeyIntent::Next));
            assert_eq!(m.focus, Some(*t));
        }
        m.handle(UiEvent::Key(KeyIntent::Next));
        assert_eq!(m.focus, Some(Target::Update));
        m.handle(UiEvent::Key(KeyIntent::Prev));
        assert_eq!(m.focus, Some(Target::Uninstall));
        m.handle(UiEvent::Key(KeyIntent::Prev));
        assert_eq!(m.focus, Some(Target::Strip));
        m.handle(UiEvent::Key(KeyIntent::Prev));
        m.handle(UiEvent::Key(KeyIntent::Prev));
        m.handle(UiEvent::Key(KeyIntent::Prev));
        m.handle(UiEvent::Key(KeyIntent::Prev));
        assert_eq!(m.focus, Some(Target::Master));
        // Activate = bấm điều khiển đang focus
        m.handle(UiEvent::Key(KeyIntent::Activate));
        assert_eq!(m.screen, Screen::Working);
    }
}
