//! Trạng thái máy mẫu dùng chung cho test của `model` và `layout`.

use crate::detect::Bitness;
use crate::machine::{Installed, MachineState, OfficeSummary};
use crate::registry::{AddinLoad, OfficeApp};

pub const OWN: &str = "0.2.0";

pub fn office_ok(apps: &[OfficeApp]) -> Result<OfficeSummary, String> {
    Ok(OfficeSummary {
        version: "Microsoft 365".into(),
        bitness: Bitness::X64,
        apps: apps.to_vec(),
    })
}

pub fn fresh() -> MachineState {
    MachineState {
        office: office_ok(&OfficeApp::ALL),
        installed: None,
        host_running: false,
    }
}

pub fn no_office() -> MachineState {
    MachineState {
        office: Err("Không có Office".into()),
        installed: None,
        host_running: false,
    }
}

pub fn installed(version: &str, master: bool, apps: [AddinLoad; 3]) -> MachineState {
    MachineState {
        office: office_ok(&OfficeApp::ALL),
        installed: Some(Installed {
            version: version.into(),
            bitness: Bitness::X64,
            master,
            apps,
            choices: [true, true, false],
            strip: false,
        }),
        host_running: true,
    }
}

pub fn all_on() -> [AddinLoad; 3] {
    [AddinLoad::On; 3]
}
