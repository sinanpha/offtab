//! Dò phiên bản Microsoft Office, kiến trúc (x64/x86), phát hiện bản Microsoft Store
//! và kiểm tra các chính sách (Group Policy / Trust Center) chặn COM add-in.

use std::fs::File;
use std::io::{Read, Seek, SeekFrom};
use std::path::{Path, PathBuf};

use windows::core::PCWSTR;
use windows::Win32::System::Registry::{
    RegCloseKey, RegOpenKeyExW, RegQueryValueExW, HKEY, HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE,
    KEY_READ, KEY_WOW64_32KEY, KEY_WOW64_64KEY, REG_DWORD, REG_EXPAND_SZ, REG_SAM_FLAGS, REG_SZ,
    REG_VALUE_TYPE,
};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Bitness {
    X64,
    X86,
}

impl Bitness {
    pub fn label(self) -> &'static str {
        match self {
            Bitness::X64 => "x64 (64-bit)",
            Bitness::X86 => "x86 (32-bit)",
        }
    }

    pub fn addin_bundle_filename(self) -> &'static str {
        match self {
            Bitness::X64 => "offtab_addin_x64.dll",
            Bitness::X86 => "offtab_addin_x86.dll",
        }
    }
}

#[derive(Debug, Clone)]
pub struct OfficeEnvironment {
    pub bitness: Bitness,
    pub version: String,
    pub apps_found: Vec<(&'static str, PathBuf)>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum RejectReason {
    NotInstalled,
    MicrosoftStore(PathBuf),
    UnsupportedVersion(String),
    BlockedByPolicy(Vec<String>),
}

impl std::fmt::Display for RejectReason {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            RejectReason::NotInstalled => write!(
                f,
                "Không tìm thấy Microsoft Word, Excel hoặc PowerPoint (Office 16+) trên máy này."
            ),
            RejectReason::MicrosoftStore(path) => write!(
                f,
                "Phát hiện Microsoft Office bản Microsoft Store (MSIX/Centennial) tại '{}'.\n\
                 Bản Store chạy trong hộp cát và không hỗ trợ nạp COM add-in ngoài. \
                 Vui lòng dùng Office bản Click-to-Run hoặc MSI (Office 2016/2019/2021/365).",
                path.display()
            ),
            RejectReason::UnsupportedVersion(ver) => write!(
                f,
                "Phát hiện Office phiên bản {ver}, cũ hơn yêu cầu tối thiểu (Office 16.0 — Office 2016/2019/2021/365)."
            ),
            RejectReason::BlockedByPolicy(items) => {
                writeln!(
                    f,
                    "Chính sách bảo mật của máy/tổ chức đang chặn COM add-in chưa ký số:"
                )?;
                for item in items {
                    writeln!(f, "  - {item}")?;
                }
                write!(
                    f,
                    "OffTab phiên bản 1 chưa ký số Authenticode nên không thể nạp khi các chính sách trên đang bật."
                )
            }
        }
    }
}

/// Kiểm tra toàn diện môi trường Office trên máy hiện tại.
pub fn detect_office() -> Result<OfficeEnvironment, RejectReason> {
    let apps_found = find_office_executables();

    // 1. Từ chối bản Microsoft Store (\WindowsApps\)
    for (_, path) in &apps_found {
        if is_ms_store_path(path) {
            return Err(RejectReason::MicrosoftStore(path.clone()));
        }
    }

    // 2. Kiểm tra phiên bản Office (Click-to-Run hoặc MSI)
    let (version, major_version, ctr_bitness) = detect_office_version_and_ctr_bitness();
    if apps_found.is_empty() && major_version == 0 {
        return Err(RejectReason::NotInstalled);
    }
    if major_version > 0 && major_version < 16 {
        return Err(RejectReason::UnsupportedVersion(version));
    }

    // 3. Kiểm tra chính sách chặn COM add-in
    let policy_blocks = detect_blocking_policies();
    if !policy_blocks.is_empty() {
        return Err(RejectReason::BlockedByPolicy(policy_blocks));
    }

    // 4. Xác định bitness: ưu tiên đọc PE header của chính file EXE Office, sau đó mới tới ClickToRun Platform.
    let bitness = apps_found
        .iter()
        .find_map(|(_, path)| pe_bitness_of_file(path))
        .or(ctr_bitness)
        .ok_or(RejectReason::NotInstalled)?;

    Ok(OfficeEnvironment {
        bitness,
        version: if version.is_empty() {
            "16.0+".to_string()
        } else {
            version
        },
        apps_found,
    })
}

fn find_office_executables() -> Vec<(&'static str, PathBuf)> {
    const APPS: [(&str, &str); 3] = [
        ("Word", "Winword.exe"),
        ("Excel", "excel.exe"),
        ("PowerPoint", "powerpnt.exe"),
    ];
    let mut found = Vec::new();
    for (label, exe) in APPS {
        let subkey = format!(r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe}");
        let path_opt = read_reg_string(HKEY_LOCAL_MACHINE, &subkey, "", KEY_WOW64_64KEY)
            .or_else(|| read_reg_string(HKEY_LOCAL_MACHINE, &subkey, "", KEY_WOW64_32KEY));
        if let Some(raw) = path_opt {
            let trimmed = raw.trim().trim_matches('"');
            if !trimmed.is_empty() {
                found.push((label, PathBuf::from(trimmed)));
            }
        }
    }
    found
}

fn detect_office_version_and_ctr_bitness() -> (String, u32, Option<Bitness>) {
    const CTR_KEY: &str = r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration";
    for view in [KEY_WOW64_64KEY, KEY_WOW64_32KEY] {
        if let Some(ver) = read_reg_string(HKEY_LOCAL_MACHINE, CTR_KEY, "VersionToReport", view) {
            let major = parse_major_version(&ver).unwrap_or(0);
            let bitness = read_reg_string(HKEY_LOCAL_MACHINE, CTR_KEY, "Platform", view)
                .and_then(|p| parse_platform(&p));
            return (ver, major, bitness);
        }
    }

    // Fallback kiểm tra nhánh MSI (16.0 trước, rồi các bản cũ 15.0/14.0/12.0 để báo lỗi rõ)
    for (ver_str, major) in [("16.0", 16), ("15.0", 15), ("14.0", 14), ("12.0", 12)] {
        for app in ["Word", "Excel", "PowerPoint"] {
            let subkey = format!(r"SOFTWARE\Microsoft\Office\{ver_str}\{app}\InstallRoot");
            for (view, bit) in [
                (KEY_WOW64_64KEY, Bitness::X64),
                (KEY_WOW64_32KEY, Bitness::X86),
            ] {
                if read_reg_string(HKEY_LOCAL_MACHINE, &subkey, "Path", view).is_some() {
                    return (ver_str.to_string(), major, Some(bit));
                }
            }
        }
    }

    (String::new(), 0, None)
}

fn detect_blocking_policies() -> Vec<String> {
    let mut blocks = Vec::new();
    for app in ["Word", "Excel", "PowerPoint"] {
        let policy_key = format!(r"Software\Policies\Microsoft\Office\16.0\{app}\Security");
        let user_key = format!(r"Software\Microsoft\Office\16.0\{app}\Security");

        for (hive, hive_name) in [(HKEY_LOCAL_MACHINE, "HKLM"), (HKEY_CURRENT_USER, "HKCU")] {
            if read_reg_dword(hive, &policy_key, "RequireAddinSig") == Some(1) {
                blocks.push(format!("{hive_name}\\{policy_key}\\RequireAddinSig = 1"));
            }
            if read_reg_dword(hive, &policy_key, "DisableAllAddins") == Some(1) {
                blocks.push(format!("{hive_name}\\{policy_key}\\DisableAllAddins = 1"));
            }
        }
        if read_reg_dword(HKEY_CURRENT_USER, &user_key, "DisableAllAddins") == Some(1) {
            blocks.push(format!("HKCU\\{user_key}\\DisableAllAddins = 1"));
        }
        if read_reg_dword(HKEY_CURRENT_USER, &user_key, "RequireAddinSig") == Some(1) {
            blocks.push(format!("HKCU\\{user_key}\\RequireAddinSig = 1"));
        }
    }
    blocks
}

pub fn is_ms_store_path(path: &Path) -> bool {
    let s = path.to_string_lossy().to_ascii_lowercase();
    s.contains(r"\windowsapps\")
}

pub fn parse_major_version(ver: &str) -> Option<u32> {
    ver.trim().split('.').next()?.parse::<u32>().ok()
}

pub fn parse_platform(platform: &str) -> Option<Bitness> {
    match platform.trim().to_ascii_lowercase().as_str() {
        "x64" | "amd64" | "64" => Some(Bitness::X64),
        "x86" | "i386" | "32" => Some(Bitness::X86),
        _ => None,
    }
}

/// Đọc trường `Machine` trong PE header của file thực thi Windows.
pub fn pe_bitness_of_file(path: &Path) -> Option<Bitness> {
    let mut file = File::open(path).ok()?;
    let mut dos = [0u8; 64];
    file.read_exact(&mut dos).ok()?;
    if &dos[0..2] != b"MZ" {
        return None;
    }
    let pe_offset = u32::from_le_bytes([dos[60], dos[61], dos[62], dos[63]]) as u64;
    file.seek(SeekFrom::Start(pe_offset)).ok()?;
    let mut pe_hdr = [0u8; 6];
    file.read_exact(&mut pe_hdr).ok()?;
    pe_bitness_from_header(&pe_hdr)
}

pub fn pe_bitness_from_header(pe_hdr: &[u8; 6]) -> Option<Bitness> {
    if &pe_hdr[0..4] != b"PE\0\0" {
        return None;
    }
    let machine = u16::from_le_bytes([pe_hdr[4], pe_hdr[5]]);
    match machine {
        0x8664 => Some(Bitness::X64),
        0x014c => Some(Bitness::X86),
        _ => None,
    }
}

fn read_reg_string(
    hive: HKEY,
    subkey: &str,
    value_name: &str,
    view: REG_SAM_FLAGS,
) -> Option<String> {
    let subkey_w = to_wide(subkey);
    let mut hkey = HKEY::default();
    let status = unsafe {
        RegOpenKeyExW(
            hive,
            PCWSTR(subkey_w.as_ptr()),
            Some(0),
            KEY_READ | view,
            &mut hkey,
        )
    };
    if status.is_err() {
        return None;
    }

    let val_w = to_wide(value_name);
    let val_ptr = if value_name.is_empty() {
        PCWSTR::null()
    } else {
        PCWSTR(val_w.as_ptr())
    };
    let mut reg_type = REG_VALUE_TYPE::default();
    let mut byte_len = 0u32;
    let status = unsafe {
        RegQueryValueExW(
            hkey,
            val_ptr,
            None,
            Some(&mut reg_type),
            None,
            Some(&mut byte_len),
        )
    };
    if status.is_err() || byte_len == 0 || (reg_type != REG_SZ && reg_type != REG_EXPAND_SZ) {
        unsafe {
            let _ = RegCloseKey(hkey);
        }
        return None;
    }

    let mut buf = vec![0u16; (byte_len as usize).div_ceil(2)];
    let status = unsafe {
        RegQueryValueExW(
            hkey,
            val_ptr,
            None,
            Some(&mut reg_type),
            Some(buf.as_mut_ptr() as *mut u8),
            Some(&mut byte_len),
        )
    };
    unsafe {
        let _ = RegCloseKey(hkey);
    }
    if status.is_err() {
        return None;
    }

    let nul_pos = buf.iter().position(|&c| c == 0).unwrap_or(buf.len());
    Some(String::from_utf16_lossy(&buf[..nul_pos]))
}

fn read_reg_dword(hive: HKEY, subkey: &str, value_name: &str) -> Option<u32> {
    let subkey_w = to_wide(subkey);
    let mut hkey = HKEY::default();
    let status = unsafe {
        RegOpenKeyExW(
            hive,
            PCWSTR(subkey_w.as_ptr()),
            Some(0),
            KEY_READ,
            &mut hkey,
        )
    };
    if status.is_err() {
        return None;
    }
    let val_w = to_wide(value_name);
    let mut reg_type = REG_VALUE_TYPE::default();
    let mut data = 0u32;
    let mut byte_len = std::mem::size_of::<u32>() as u32;
    let status = unsafe {
        RegQueryValueExW(
            hkey,
            PCWSTR(val_w.as_ptr()),
            None,
            Some(&mut reg_type),
            Some(&mut data as *mut u32 as *mut u8),
            Some(&mut byte_len),
        )
    };
    unsafe {
        let _ = RegCloseKey(hkey);
    }
    if status.is_ok() && reg_type == REG_DWORD {
        Some(data)
    } else {
        None
    }
}

fn to_wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_pe_machine_headers_for_x64_and_x86() {
        assert_eq!(
            pe_bitness_from_header(&[b'P', b'E', 0, 0, 0x64, 0x86]),
            Some(Bitness::X64)
        );
        assert_eq!(
            pe_bitness_from_header(&[b'P', b'E', 0, 0, 0x4c, 0x01]),
            Some(Bitness::X86)
        );
        assert_eq!(
            pe_bitness_from_header(&[b'M', b'Z', 0, 0, 0x64, 0x86]),
            None
        );
    }

    #[test]
    fn detects_microsoft_store_paths() {
        assert!(is_ms_store_path(Path::new(
            r"C:\Program Files\WindowsApps\Microsoft.Office.Desktop.Word_16.0\Office16\WINWORD.EXE"
        )));
        assert!(!is_ms_store_path(Path::new(
            r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"
        )));
    }

    #[test]
    fn parses_office_major_versions_and_platforms() {
        assert_eq!(parse_major_version("16.0.17928.20114"), Some(16));
        assert_eq!(parse_major_version("15.0.5000.1000"), Some(15));
        assert_eq!(parse_platform("x64"), Some(Bitness::X64));
        assert_eq!(parse_platform("x86"), Some(Bitness::X86));
        assert_eq!(parse_platform("arm"), None);
    }
}
