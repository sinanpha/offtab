//! Ghi và xoá khoá Registry dưới `HKEY_CURRENT_USER` (không cần quyền Administrator).

use std::path::Path;

use windows::core::PCWSTR;
use windows::Win32::System::Registry::{
    RegCloseKey, RegCreateKeyExW, RegDeleteTreeW, RegOpenKeyExW, RegSetValueExW, HKEY,
    HKEY_CURRENT_USER, KEY_WOW64_32KEY, KEY_WOW64_64KEY, KEY_WRITE, REG_DWORD,
    REG_OPTION_NON_VOLATILE, REG_SAM_FLAGS, REG_SZ,
};

use crate::detect::Bitness;

pub const PROG_ID: &str = "OffTab.Connect";
pub const CLSID_STR: &str = "{7E4C9A10-3B2F-4D88-9A41-6F8E2C1B4D01}";
const UNINSTALL_PARENT: &str = r"Software\Microsoft\Windows\CurrentVersion\Uninstall";
const UNINSTALL_KEY_NAME: &str = "OffTab";
const OFFICE_APPS: [&str; 3] = ["Word", "Excel", "PowerPoint"];

fn wow64_view(bitness: Bitness) -> REG_SAM_FLAGS {
    match bitness {
        Bitness::X64 => KEY_WOW64_64KEY,
        Bitness::X86 => KEY_WOW64_32KEY,
    }
}

/// Đăng ký COM InprocServer32 + Office Addins cho Word, Excel, PowerPoint + mục Installed Apps dưới HKCU.
pub fn register_hkcu(bitness: Bitness, dll_path: &Path, setup_exe: &Path) -> Result<(), String> {
    let view = wow64_view(bitness);
    let dll_str = dll_path.to_string_lossy();

    // 1. ProgID -> CLSID
    set_reg_sz(
        &format!(r"Software\Classes\{PROG_ID}"),
        "",
        "OffTab — Thanh tab cho Microsoft Office",
        view,
    )?;
    set_reg_sz(
        &format!(r"Software\Classes\{PROG_ID}\CLSID"),
        "",
        CLSID_STR,
        view,
    )?;

    // 2. CLSID -> InprocServer32
    let clsid_key = format!(r"Software\Classes\CLSID\{CLSID_STR}");
    set_reg_sz(&clsid_key, "", PROG_ID, view)?;
    set_reg_sz(&format!(r"{clsid_key}\ProgID"), "", PROG_ID, view)?;
    let inproc = format!(r"{clsid_key}\InprocServer32");
    set_reg_sz(&inproc, "", &dll_str, view)?;
    set_reg_sz(&inproc, "ThreadingModel", "Apartment", view)?;

    // 3. Office Addins (Word, Excel, PowerPoint), LoadBehavior = 3
    for app in OFFICE_APPS {
        let addin_key = format!(r"Software\Microsoft\Office\{app}\Addins\{PROG_ID}");
        set_reg_sz(&addin_key, "FriendlyName", "OffTab", view)?;
        set_reg_sz(
            &addin_key,
            "Description",
            "Thanh tab kieu Chrome cho Microsoft Office",
            view,
        )?;
        set_reg_dword(&addin_key, "LoadBehavior", 3, view)?;
        set_reg_dword(&addin_key, "CommandLineSafe", 1, view)?;
    }

    // 4. Đăng ký mục gỡ cài đặt trong Windows Settings -> Installed Apps (HKCU, không cần Admin).
    let uninstall_key = format!(r"{UNINSTALL_PARENT}\{UNINSTALL_KEY_NAME}");
    let install_loc = setup_exe
        .parent()
        .map(|p| p.to_string_lossy().into_owned())
        .unwrap_or_default();
    let uninstall_cmd = format!("\"{}\" --uninstall", setup_exe.display());
    set_reg_sz(&uninstall_key, "DisplayName", "OffTab", KEY_WOW64_64KEY)?;
    set_reg_sz(
        &uninstall_key,
        "DisplayVersion",
        env!("CARGO_PKG_VERSION"),
        KEY_WOW64_64KEY,
    )?;
    set_reg_sz(&uninstall_key, "Publisher", "OffTab", KEY_WOW64_64KEY)?;
    if !install_loc.is_empty() {
        set_reg_sz(
            &uninstall_key,
            "InstallLocation",
            &install_loc,
            KEY_WOW64_64KEY,
        )?;
    }
    set_reg_sz(
        &uninstall_key,
        "UninstallString",
        &uninstall_cmd,
        KEY_WOW64_64KEY,
    )?;
    set_reg_dword(&uninstall_key, "NoModify", 1, KEY_WOW64_64KEY)?;
    set_reg_dword(&uninstall_key, "NoRepair", 1, KEY_WOW64_64KEY)?;

    Ok(())
}

/// Xoá toàn bộ khoá HKCU của OffTab ở cả hai nhánh 64-bit và 32-bit.
pub fn unregister_hkcu() {
    for view in [KEY_WOW64_64KEY, KEY_WOW64_32KEY] {
        delete_tree(r"Software\Classes", PROG_ID, view);
        delete_tree(r"Software\Classes\CLSID", CLSID_STR, view);
        delete_tree(UNINSTALL_PARENT, UNINSTALL_KEY_NAME, view);
        for app in OFFICE_APPS {
            let parent = format!(r"Software\Microsoft\Office\{app}\Addins");
            delete_tree(&parent, PROG_ID, view);
        }
    }
}

fn set_reg_sz(
    subkey: &str,
    value_name: &str,
    value: &str,
    view: REG_SAM_FLAGS,
) -> Result<(), String> {
    let subkey_w = to_wide(subkey);
    let mut hkey = HKEY::default();
    let status = unsafe {
        RegCreateKeyExW(
            HKEY_CURRENT_USER,
            PCWSTR(subkey_w.as_ptr()),
            Some(0),
            PCWSTR::null(),
            REG_OPTION_NON_VOLATILE,
            KEY_WRITE | view,
            None,
            &mut hkey,
            None,
        )
    };
    if status.is_err() {
        return Err(format!("Không thể tạo khoá HKCU\\{subkey}: {status:?}"));
    }

    let val_name_w = to_wide(value_name);
    let val_ptr = if value_name.is_empty() {
        PCWSTR::null()
    } else {
        PCWSTR(val_name_w.as_ptr())
    };
    let data_w = to_wide(value);
    let data_bytes =
        unsafe { std::slice::from_raw_parts(data_w.as_ptr() as *const u8, data_w.len() * 2) };
    let res = unsafe { RegSetValueExW(hkey, val_ptr, Some(0), REG_SZ, Some(data_bytes)) };
    unsafe {
        let _ = RegCloseKey(hkey);
    }
    if res.is_err() {
        return Err(format!(
            "Không thể ghi giá trị '{value_name}' trong HKCU\\{subkey}: {res:?}"
        ));
    }
    Ok(())
}

fn set_reg_dword(
    subkey: &str,
    value_name: &str,
    value: u32,
    view: REG_SAM_FLAGS,
) -> Result<(), String> {
    let subkey_w = to_wide(subkey);
    let mut hkey = HKEY::default();
    let status = unsafe {
        RegCreateKeyExW(
            HKEY_CURRENT_USER,
            PCWSTR(subkey_w.as_ptr()),
            Some(0),
            PCWSTR::null(),
            REG_OPTION_NON_VOLATILE,
            KEY_WRITE | view,
            None,
            &mut hkey,
            None,
        )
    };
    if status.is_err() {
        return Err(format!("Không thể tạo khoá HKCU\\{subkey}: {status:?}"));
    }

    let val_name_w = to_wide(value_name);
    let bytes = value.to_le_bytes();
    let res = unsafe {
        RegSetValueExW(
            hkey,
            PCWSTR(val_name_w.as_ptr()),
            Some(0),
            REG_DWORD,
            Some(&bytes),
        )
    };
    unsafe {
        let _ = RegCloseKey(hkey);
    }
    if res.is_err() {
        return Err(format!(
            "Không thể ghi DWORD '{value_name}' trong HKCU\\{subkey}: {res:?}"
        ));
    }
    Ok(())
}

fn delete_tree(parent_subkey: &str, child_name: &str, view: REG_SAM_FLAGS) {
    let parent_w = to_wide(parent_subkey);
    let mut hkey = HKEY::default();
    let status = unsafe {
        RegOpenKeyExW(
            HKEY_CURRENT_USER,
            PCWSTR(parent_w.as_ptr()),
            Some(0),
            KEY_WRITE | view,
            &mut hkey,
        )
    };
    if status.is_err() {
        return;
    }
    let child_w = to_wide(child_name);
    unsafe {
        let _ = RegDeleteTreeW(hkey, PCWSTR(child_w.as_ptr()));
        let _ = RegCloseKey(hkey);
    }
}

fn to_wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}
