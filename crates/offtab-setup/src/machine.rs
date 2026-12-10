//! Đọc trạng thái máy (Office, OffTab đã cài, host đang chạy) và chọn trang đầu tiên.

use std::path::Path;

use windows::core::BOOL;
use windows::Win32::Foundation::{HWND, LPARAM};
use windows::Win32::System::Threading::GetCurrentProcessId;
use windows::Win32::UI::WindowsAndMessaging::{
    EnumWindows, GetClassNameW, GetWindowThreadProcessId,
};

use crate::detect::{detect_office, Bitness, OfficeEnvironment};
use crate::registry::{AddinLoad, AppChoices, OfficeApp, Reg};

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct OfficeSummary {
    pub version: String,
    pub bitness: Bitness,
    pub apps: Vec<OfficeApp>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Installed {
    pub version: String,
    pub bitness: Bitness,
    pub master: bool,
    pub apps: [AddinLoad; 3],
    pub choices: AppChoices,
    /// Xoá thông tin cá nhân khỏi tài liệu khi lưu.
    pub strip: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MachineState {
    pub office: Result<OfficeSummary, String>,
    pub installed: Option<Installed>,
    pub host_running: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Page {
    Install { can_install: bool },
    Control { update_to: Option<String> },
}

fn parts(v: &str) -> Vec<u64> {
    v.split('.')
        .map(|p| p.trim().parse::<u64>().unwrap_or(0))
        .collect()
}

/// So sánh từng số `a.b.c`; thiếu = 0, phần không phải số = 0.
pub fn is_newer(candidate: &str, installed: &str) -> bool {
    let (a, b) = (parts(candidate), parts(installed));
    for i in 0..a.len().max(b.len()) {
        let (x, y) = (
            a.get(i).copied().unwrap_or(0),
            b.get(i).copied().unwrap_or(0),
        );
        if x != y {
            return x > y;
        }
    }
    false
}

pub fn choose_page(state: &MachineState, own_version: &str) -> Page {
    match &state.installed {
        None => Page::Install {
            can_install: state.office.is_ok(),
        },
        Some(inst) => Page::Control {
            update_to: is_newer(own_version, &inst.version).then(|| own_version.to_string()),
        },
    }
}

pub fn office_summary(env: &OfficeEnvironment) -> OfficeSummary {
    let apps = env
        .apps_found
        .iter()
        .filter_map(|(name, _)| match *name {
            "Word" => Some(OfficeApp::Word),
            "Excel" => Some(OfficeApp::Excel),
            "PowerPoint" => Some(OfficeApp::PowerPoint),
            _ => None,
        })
        .collect();
    OfficeSummary {
        version: env.version.clone(),
        bitness: env.bitness,
        apps,
    }
}

pub fn read_machine_state(reg: &Reg, bin: &Path) -> MachineState {
    let office = detect_office()
        .map(|e| office_summary(&e))
        .map_err(|r| r.to_string());
    let installed = reg
        .installed_version()
        .filter(|_| bin.join("offtab.exe").exists())
        .map(|version| {
            let bitness = reg.installed_bitness().unwrap_or(Bitness::X64);
            Installed {
                version,
                bitness,
                master: reg.master_enabled(),
                apps: OfficeApp::ALL
                    .map(|a| reg.effective_load(a, bitness, &bin.join(crate::install::ADDIN_DLL))),
                choices: reg.remembered_choices(),
                strip: bin.parent().is_some_and(crate::install::strip_enabled),
            }
        });
    MachineState {
        office,
        installed,
        host_running: host_window_open(),
    }
}

/// Có cửa sổ top-level lớp `OffTabFrame*` của tiến trình khác tiến trình này.
fn host_window_open() -> bool {
    unsafe extern "system" fn each(hwnd: HWND, lparam: LPARAM) -> BOOL {
        let found = &mut *(lparam.0 as *mut bool);
        let mut buf = [0u16; 64];
        let n = GetClassNameW(hwnd, &mut buf);
        if n > 0 && String::from_utf16_lossy(&buf[..n as usize]).starts_with("OffTabFrame") {
            let mut pid = 0u32;
            GetWindowThreadProcessId(hwnd, Some(&mut pid));
            if pid != GetCurrentProcessId() {
                *found = true;
                return BOOL(0);
            }
        }
        BOOL(1)
    }
    let mut found = false;
    unsafe {
        let _ = EnumWindows(Some(each), LPARAM(&mut found as *mut bool as isize));
    }
    found
}

#[cfg(test)]
mod tests {
    use super::*;

    fn office() -> Result<OfficeSummary, String> {
        Ok(OfficeSummary {
            version: "16.0".into(),
            bitness: Bitness::X64,
            apps: vec![OfficeApp::Word],
        })
    }

    fn installed(version: &str) -> Option<Installed> {
        Some(Installed {
            version: version.into(),
            bitness: Bitness::X64,
            master: true,
            apps: [AddinLoad::On; 3],
            choices: [true; 3],
            strip: false,
        })
    }

    fn state(office: Result<OfficeSummary, String>, installed: Option<Installed>) -> MachineState {
        MachineState {
            office,
            installed,
            host_running: false,
        }
    }

    #[test]
    fn version_comparison() {
        assert!(is_newer("0.2.0", "0.1.9"));
        assert!(is_newer("0.10.0", "0.9.0"));
        assert!(!is_newer("0.2.0", "0.2.0"));
        assert!(!is_newer("0.1.0", "0.2"));
        assert!(is_newer("1.0", "0.9.9"));
        assert!(!is_newer("0.2.x", "0.2.0"));
    }

    #[test]
    fn page_choice_follows_the_spec_table() {
        let no_office = || Err("no office".to_string());
        assert_eq!(
            choose_page(&state(no_office(), None), "0.2.0"),
            Page::Install { can_install: false }
        );
        assert_eq!(
            choose_page(&state(office(), None), "0.2.0"),
            Page::Install { can_install: true }
        );
        assert_eq!(
            choose_page(&state(office(), installed("0.2.0")), "0.2.0"),
            Page::Control { update_to: None }
        );
        assert_eq!(
            choose_page(&state(office(), installed("0.1.0")), "0.2.0"),
            Page::Control {
                update_to: Some("0.2.0".into())
            }
        );
        assert_eq!(
            choose_page(&state(office(), installed("0.3.0")), "0.2.0"),
            Page::Control { update_to: None }
        );
        assert_eq!(
            choose_page(&state(no_office(), installed("0.2.0")), "0.2.0"),
            Page::Control { update_to: None }
        );
    }

    #[test]
    fn office_summary_maps_known_apps_and_drops_unknown() {
        let env = OfficeEnvironment {
            bitness: Bitness::X86,
            version: "16.0.1".into(),
            apps_found: vec![
                ("Excel", "a.exe".into()),
                ("Visio", "b.exe".into()),
                ("PowerPoint", "c.exe".into()),
            ],
        };
        let s = office_summary(&env);
        assert_eq!(s.version, "16.0.1");
        assert_eq!(s.bitness, Bitness::X86);
        assert_eq!(s.apps, vec![OfficeApp::Excel, OfficeApp::PowerPoint]);
    }
}
