//! Ghi và xoá khoá Registry dưới `HKEY_CURRENT_USER` (không cần quyền Administrator).
//!
//! Mọi thao tác đi qua [`Reg`]: `Reg::real()` ghi vào khoá thật, `Reg::test(name)` ghi vào
//! `HKCU\Software\OffTabTest\<name>\...` để test không đụng bản OffTab đang cài trên máy.

use std::path::Path;

use windows::core::{PCWSTR, PWSTR};
use windows::Win32::Foundation::ERROR_MORE_DATA;
use windows::Win32::System::Registry::{
    RegCloseKey, RegCreateKeyExW, RegDeleteTreeW, RegDeleteValueW, RegEnumValueW, RegOpenKeyExW,
    RegQueryValueExW, RegSetValueExW, HKEY, HKEY_CURRENT_USER, KEY_READ, KEY_SET_VALUE,
    KEY_WOW64_32KEY, KEY_WOW64_64KEY, KEY_WRITE, REG_BINARY, REG_DWORD, REG_OPTION_NON_VOLATILE,
    REG_SAM_FLAGS, REG_SZ, REG_VALUE_TYPE,
};

use crate::detect::Bitness;

pub const PROG_ID: &str = "OffTab.Connect";
pub const CLSID_STR: &str = "{7E4C9A10-3B2F-4D88-9A41-6F8E2C1B4D01}";
const UNINSTALL_PARENT: &str = r"Software\Microsoft\Windows\CurrentVersion\Uninstall";
const UNINSTALL_KEY_NAME: &str = "OffTab";
#[allow(dead_code)] // chỉ dùng qua `Reg::test`
const TEST_ROOT: &str = r"Software\OffTabTest";

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OfficeApp {
    Word,
    Excel,
    PowerPoint,
}

impl OfficeApp {
    pub const ALL: [OfficeApp; 3] = [OfficeApp::Word, OfficeApp::Excel, OfficeApp::PowerPoint];

    pub fn reg_name(self) -> &'static str {
        match self {
            OfficeApp::Word => "Word",
            OfficeApp::Excel => "Excel",
            OfficeApp::PowerPoint => "PowerPoint",
        }
    }

    pub fn label(self) -> &'static str {
        self.reg_name()
    }

    pub fn index(self) -> usize {
        match self {
            OfficeApp::Word => 0,
            OfficeApp::Excel => 1,
            OfficeApp::PowerPoint => 2,
        }
    }
}

/// Lựa chọn bật/tắt theo từng ứng dụng, theo thứ tự `OfficeApp::index`.
pub type AppChoices = [bool; 3];

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AddinLoad {
    On,
    Off,
    DisabledByOffice,
    Missing,
}

pub fn addin_load_from(value: Option<u32>) -> AddinLoad {
    match value {
        Some(3) => AddinLoad::On,
        Some(2) => AddinLoad::DisabledByOffice,
        Some(_) => AddinLoad::Off,
        None => AddinLoad::Missing,
    }
}

/// `blob` có chứa `path` mã UTF-16LE (không phân biệt hoa thường) hay không.
pub fn blob_mentions_path(blob: &[u8], path: &str) -> bool {
    let units: Vec<u16> = utf16_units(blob);
    let needle = String::from_utf16_lossy(&units).to_lowercase();
    // Blob có thể lệch 1 byte so với ranh giới u16: thử cả hai cách cắt.
    let shifted: Vec<u16> = utf16_units(blob.get(1..).unwrap_or_default());
    let shifted = String::from_utf16_lossy(&shifted).to_lowercase();
    let path = path.to_lowercase();
    !path.is_empty() && (needle.contains(&path) || shifted.contains(&path))
}

fn utf16_units(bytes: &[u8]) -> Vec<u16> {
    bytes
        .as_chunks::<2>()
        .0
        .iter()
        .map(|c| u16::from_le_bytes(*c))
        .collect()
}

fn wow64_view(bitness: Bitness) -> REG_SAM_FLAGS {
    match bitness {
        Bitness::X64 => KEY_WOW64_64KEY,
        Bitness::X86 => KEY_WOW64_32KEY,
    }
}

/// Điểm vào duy nhất để đọc/ghi Registry; `base` là tiền tố của mọi đường dẫn dưới HKCU.
pub struct Reg {
    base: String,
}

impl Reg {
    pub fn real() -> Self {
        Reg {
            base: String::new(),
        }
    }

    #[cfg(test)]
    pub fn test(name: &str) -> Self {
        Reg {
            base: format!(r"{TEST_ROOT}\{name}\"),
        }
    }

    /// Xoá cả khoá thử (và `OffTabTest` nếu đã rỗng). Không làm gì với `Reg::real()`.
    #[cfg(test)]
    pub fn wipe_test_root(&self) {
        if !self.base.starts_with(TEST_ROOT) {
            return;
        }
        let trimmed = self.base.trim_end_matches('\\');
        if let Some((parent, name)) = trimmed.rsplit_once('\\') {
            delete_tree(parent, name, KEY_WOW64_64KEY);
        }
        let root_w = to_wide(TEST_ROOT);
        unsafe {
            // Chỉ thành công khi không còn khoá thử nào khác (test chạy song song).
            let _ = windows::Win32::System::Registry::RegDeleteKeyW(
                HKEY_CURRENT_USER,
                PCWSTR(root_w.as_ptr()),
            );
        }
    }

    fn path(&self, p: &str) -> String {
        format!("{}{p}", self.base)
    }

    fn addin_key(&self, app: OfficeApp) -> String {
        self.path(&format!(
            r"Software\Microsoft\Office\{}\Addins\{PROG_ID}",
            app.reg_name()
        ))
    }

    /// Đăng ký COM InprocServer32 + Office Addins cho Word, Excel, PowerPoint + mục Installed Apps dưới HKCU.
    pub fn register(
        &self,
        bitness: Bitness,
        dll: &Path,
        setup_exe: &Path,
        load: AppChoices,
        size_kb: u32,
    ) -> Result<(), String> {
        let view = wow64_view(bitness);
        let dll_str = dll.to_string_lossy();

        // 1. ProgID -> CLSID
        set_reg_sz(
            &self.path(&format!(r"Software\Classes\{PROG_ID}")),
            "",
            "OffTab — Thanh tab cho Microsoft Office",
            view,
        )?;
        set_reg_sz(
            &self.path(&format!(r"Software\Classes\{PROG_ID}\CLSID")),
            "",
            CLSID_STR,
            view,
        )?;

        // 2. CLSID -> InprocServer32
        let clsid_key = self.path(&format!(r"Software\Classes\CLSID\{CLSID_STR}"));
        set_reg_sz(&clsid_key, "", PROG_ID, view)?;
        set_reg_sz(&format!(r"{clsid_key}\ProgID"), "", PROG_ID, view)?;
        let inproc = format!(r"{clsid_key}\InprocServer32");
        set_reg_sz(&inproc, "", &dll_str, view)?;
        set_reg_sz(&inproc, "ThreadingModel", "Apartment", view)?;

        // 3. Office Addins (Word, Excel, PowerPoint): LoadBehavior = 3 (bật) hoặc 0 (tắt)
        for app in OfficeApp::ALL {
            let addin_key = self.addin_key(app);
            set_reg_sz(&addin_key, "FriendlyName", "OffTab", view)?;
            set_reg_sz(
                &addin_key,
                "Description",
                "Thanh tab kieu Chrome cho Microsoft Office",
                view,
            )?;
            let lb = if load[app.index()] { 3 } else { 0 };
            set_reg_dword(&addin_key, "LoadBehavior", lb, view)?;
            set_reg_dword(&addin_key, "CommandLineSafe", 1, view)?;
        }

        // 4. Kiến trúc đã cài (để bảng điều khiển biết nhìn vào nhánh nào).
        let bitness_str = match bitness {
            Bitness::X64 => "x64",
            Bitness::X86 => "x86",
        };
        set_reg_sz(
            &self.path(r"Software\OffTab"),
            "Bitness",
            bitness_str,
            KEY_WOW64_64KEY,
        )?;

        // 5. Mục gỡ cài đặt trong Windows Settings -> Installed Apps (HKCU, không cần Admin).
        let uninstall_key = self.path(&format!(r"{UNINSTALL_PARENT}\{UNINSTALL_KEY_NAME}"));
        let install_loc = setup_exe
            .parent()
            .map(|p| p.to_string_lossy().into_owned())
            .unwrap_or_default();
        let exe = setup_exe.display();
        let v = KEY_WOW64_64KEY;
        set_reg_sz(&uninstall_key, "DisplayName", "OffTab", v)?;
        set_reg_sz(
            &uninstall_key,
            "DisplayVersion",
            env!("CARGO_PKG_VERSION"),
            v,
        )?;
        set_reg_sz(&uninstall_key, "Publisher", "OffTab", v)?;
        if !install_loc.is_empty() {
            set_reg_sz(&uninstall_key, "InstallLocation", &install_loc, v)?;
        }
        set_reg_sz(&uninstall_key, "DisplayIcon", &format!("\"{exe}\",0"), v)?;
        set_reg_sz(
            &uninstall_key,
            "UninstallString",
            &format!("\"{exe}\" --uninstall"),
            v,
        )?;
        set_reg_sz(
            &uninstall_key,
            "QuietUninstallString",
            &format!("\"{exe}\" --uninstall --yes"),
            v,
        )?;
        set_reg_dword(&uninstall_key, "EstimatedSize", size_kb, v)?;
        set_reg_dword(&uninstall_key, "NoModify", 1, v)?;
        set_reg_dword(&uninstall_key, "NoRepair", 1, v)?;

        Ok(())
    }

    /// Xoá toàn bộ khoá HKCU của OffTab ở cả hai nhánh 64-bit và 32-bit.
    pub fn unregister(&self) {
        for view in [KEY_WOW64_64KEY, KEY_WOW64_32KEY] {
            delete_tree(&self.path(r"Software\Classes"), PROG_ID, view);
            delete_tree(&self.path(r"Software\Classes\CLSID"), CLSID_STR, view);
            delete_tree(&self.path(UNINSTALL_PARENT), UNINSTALL_KEY_NAME, view);
            for app in OfficeApp::ALL {
                let parent = self.path(&format!(
                    r"Software\Microsoft\Office\{}\Addins",
                    app.reg_name()
                ));
                delete_tree(&parent, PROG_ID, view);
            }
            delete_tree(&self.path("Software"), "OffTab", view);
        }
    }

    pub fn installed_version(&self) -> Option<String> {
        let key = self.path(&format!(r"{UNINSTALL_PARENT}\{UNINSTALL_KEY_NAME}"));
        get_reg_sz(&key, "DisplayVersion", KEY_WOW64_64KEY)
    }

    pub fn installed_bitness(&self) -> Option<Bitness> {
        match get_reg_sz(&self.path(r"Software\OffTab"), "Bitness", KEY_WOW64_64KEY)?.as_str() {
            "x64" => Some(Bitness::X64),
            "x86" => Some(Bitness::X86),
            _ => None,
        }
    }

    pub fn addin_load(&self, app: OfficeApp, view: Bitness) -> AddinLoad {
        addin_load_from(get_reg_dword(
            &self.addin_key(app),
            "LoadBehavior",
            wow64_view(view),
        ))
    }

    pub fn set_addin_load(&self, app: OfficeApp, on: bool, view: Bitness) -> Result<(), String> {
        let lb = if on { 3 } else { 0 };
        set_reg_dword(&self.addin_key(app), "LoadBehavior", lb, wow64_view(view))
    }

    pub fn master_enabled(&self) -> bool {
        get_reg_dword(&self.path(r"Software\OffTab"), "Enabled", KEY_WOW64_64KEY)
            .map(|v| v != 0)
            .unwrap_or(true)
    }

    pub fn set_master_enabled(&self, on: bool) -> Result<(), String> {
        set_reg_dword(
            &self.path(r"Software\OffTab"),
            "Enabled",
            on as u32,
            KEY_WOW64_64KEY,
        )
    }

    pub fn remembered_choices(&self) -> AppChoices {
        let key = self.path(r"Software\OffTab");
        let mut c = [true; 3];
        for app in OfficeApp::ALL {
            if let Some(v) = get_reg_dword(&key, app.reg_name(), KEY_WOW64_64KEY) {
                c[app.index()] = v != 0;
            }
        }
        c
    }

    pub fn remember_choices(&self, c: AppChoices) -> Result<(), String> {
        let key = self.path(r"Software\OffTab");
        for app in OfficeApp::ALL {
            set_reg_dword(&key, app.reg_name(), c[app.index()] as u32, KEY_WOW64_64KEY)?;
        }
        Ok(())
    }

    /// Office đã tự tắt add-in (DisabledItems có mục nhắc tới `dll`) dù LoadBehavior vẫn là 3.
    pub fn disabled_by_office(&self, app: OfficeApp, dll: &Path) -> bool {
        let key = self.disabled_items_key(app);
        let dll = dll.to_string_lossy();
        enum_binary_values(&key, KEY_WOW64_64KEY)
            .iter()
            .any(|(_, blob)| blob_mentions_path(blob, &dll))
    }

    /// Trạng thái thực: `On` nhưng Office đã tắt cứng add-in thì là `DisabledByOffice`.
    pub fn effective_load(&self, app: OfficeApp, view: Bitness, dll: &Path) -> AddinLoad {
        match self.addin_load(app, view) {
            AddinLoad::On if self.disabled_by_office(app, dll) => AddinLoad::DisabledByOffice,
            other => other,
        }
    }

    fn disabled_items_key(&self, app: OfficeApp) -> String {
        self.path(&format!(
            r"Software\Microsoft\Office\16.0\{}\Resiliency\DisabledItems",
            app.reg_name()
        ))
    }

    /// Xoá các mục `DisabledItems` (Office tự tắt add-in) trỏ tới `dll`; trả số mục đã xoá.
    pub fn clear_disabled_items(&self, app: OfficeApp, dll: &Path) -> usize {
        let key = self.disabled_items_key(app);
        let dll = dll.to_string_lossy();
        let mut removed = 0;
        for (name, blob) in enum_binary_values(&key, KEY_WOW64_64KEY) {
            if blob_mentions_path(&blob, &dll) && delete_value(&key, &name, KEY_WOW64_64KEY).is_ok()
            {
                removed += 1;
            }
        }
        removed
    }
}

fn get_reg_sz(subkey: &str, value_name: &str, view: REG_SAM_FLAGS) -> Option<String> {
    let (ty, data) = query_value(subkey, value_name, view)?;
    if ty != REG_SZ {
        return None;
    }
    let units: Vec<u16> = utf16_units(&data);
    let end = units.iter().position(|&c| c == 0).unwrap_or(units.len());
    Some(String::from_utf16_lossy(&units[..end]))
}

fn get_reg_dword(subkey: &str, value_name: &str, view: REG_SAM_FLAGS) -> Option<u32> {
    let (ty, data) = query_value(subkey, value_name, view)?;
    if ty != REG_DWORD || data.len() < 4 {
        return None;
    }
    Some(u32::from_le_bytes([data[0], data[1], data[2], data[3]]))
}

fn open_key(subkey: &str, access: REG_SAM_FLAGS) -> Option<HKEY> {
    let subkey_w = to_wide(subkey);
    let mut hkey = HKEY::default();
    let status = unsafe {
        RegOpenKeyExW(
            HKEY_CURRENT_USER,
            PCWSTR(subkey_w.as_ptr()),
            Some(0),
            access,
            &mut hkey,
        )
    };
    if status.is_err() {
        None
    } else {
        Some(hkey)
    }
}

fn query_value(
    subkey: &str,
    value_name: &str,
    view: REG_SAM_FLAGS,
) -> Option<(REG_VALUE_TYPE, Vec<u8>)> {
    let hkey = open_key(subkey, KEY_READ | view)?;
    let name_w = to_wide(value_name);
    let name_ptr = if value_name.is_empty() {
        PCWSTR::null()
    } else {
        PCWSTR(name_w.as_ptr())
    };
    let mut ty = REG_VALUE_TYPE::default();
    let mut len = 0u32;
    let mut status =
        unsafe { RegQueryValueExW(hkey, name_ptr, None, Some(&mut ty), None, Some(&mut len)) };
    let mut out = None;
    if !status.is_err() {
        let mut buf = vec![0u8; len as usize];
        status = unsafe {
            RegQueryValueExW(
                hkey,
                name_ptr,
                None,
                Some(&mut ty),
                Some(buf.as_mut_ptr()),
                Some(&mut len),
            )
        };
        if !status.is_err() {
            buf.truncate(len as usize);
            out = Some((ty, buf));
        }
    }
    unsafe {
        let _ = RegCloseKey(hkey);
    }
    out
}

/// Liệt kê các giá trị REG_BINARY dưới `subkey` bằng `RegEnumValueW`.
fn enum_binary_values(subkey: &str, view: REG_SAM_FLAGS) -> Vec<(String, Vec<u8>)> {
    let Some(hkey) = open_key(subkey, KEY_READ | view) else {
        return Vec::new();
    };
    let mut out = Vec::new();
    let mut data = vec![0u8; 4096];
    let mut index = 0u32;
    loop {
        let mut name = vec![0u16; 16384];
        let mut name_len = name.len() as u32;
        let mut data_len = data.len() as u32;
        let mut ty = 0u32;
        let status = unsafe {
            RegEnumValueW(
                hkey,
                index,
                Some(PWSTR(name.as_mut_ptr())),
                &mut name_len,
                None,
                Some(&mut ty),
                Some(data.as_mut_ptr()),
                Some(&mut data_len),
            )
        };
        if status == ERROR_MORE_DATA {
            data.resize((data_len as usize).max(data.len() * 2), 0);
            continue;
        }
        if status.is_err() {
            break;
        }
        if REG_VALUE_TYPE(ty) == REG_BINARY {
            let n = String::from_utf16_lossy(&name[..name_len as usize]);
            out.push((n, data[..data_len as usize].to_vec()));
        }
        index += 1;
    }
    unsafe {
        let _ = RegCloseKey(hkey);
    }
    out
}

fn delete_value(subkey: &str, value_name: &str, view: REG_SAM_FLAGS) -> Result<(), String> {
    let hkey = open_key(subkey, KEY_SET_VALUE | view)
        .ok_or_else(|| format!("Không mở được khoá HKCU\\{subkey}"))?;
    let name_w = to_wide(value_name);
    let res = unsafe { RegDeleteValueW(hkey, PCWSTR(name_w.as_ptr())) };
    unsafe {
        let _ = RegCloseKey(hkey);
    }
    if res.is_err() {
        return Err(format!(
            "Không xoá được giá trị '{value_name}' trong HKCU\\{subkey}: {res:?}"
        ));
    }
    Ok(())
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

#[cfg(test)]
impl Reg {
    /// Chỉ cho test: ghi một mục DisabledItems trỏ tới `dll` như Office làm sau khi add-in gây lỗi.
    pub(crate) fn put_disabled_item_for_test(&self, app: OfficeApp, name: &str, dll: &Path) {
        let key = self.disabled_items_key(app);
        set_reg_binary(&key, name, &utf16_blob(&dll.to_string_lossy()));
    }
}

#[cfg(test)]
pub(crate) fn set_reg_binary(subkey: &str, name: &str, data: &[u8]) {
    let subkey_w = to_wide(subkey);
    let mut hkey = HKEY::default();
    let st = unsafe {
        RegCreateKeyExW(
            HKEY_CURRENT_USER,
            PCWSTR(subkey_w.as_ptr()),
            Some(0),
            PCWSTR::null(),
            REG_OPTION_NON_VOLATILE,
            KEY_WRITE | KEY_WOW64_64KEY,
            None,
            &mut hkey,
            None,
        )
    };
    assert!(!st.is_err(), "create {subkey}: {st:?}");
    let name_w = to_wide(name);
    let res = unsafe {
        RegSetValueExW(
            hkey,
            PCWSTR(name_w.as_ptr()),
            Some(0),
            REG_BINARY,
            Some(data),
        )
    };
    unsafe {
        let _ = RegCloseKey(hkey);
    }
    assert!(!res.is_err(), "set {name}: {res:?}");
}

#[cfg(test)]
pub(crate) fn utf16_blob(path: &str) -> Vec<u8> {
    let mut blob = vec![1, 0, 0, 0];
    blob.extend(path.encode_utf16().flat_map(u16::to_le_bytes));
    blob.extend([0, 0]);
    blob
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn load_behavior_values_map_to_states() {
        assert_eq!(addin_load_from(Some(3)), AddinLoad::On);
        assert_eq!(addin_load_from(Some(0)), AddinLoad::Off);
        assert_eq!(addin_load_from(Some(2)), AddinLoad::DisabledByOffice);
        assert_eq!(addin_load_from(None), AddinLoad::Missing);
        assert_eq!(addin_load_from(Some(9)), AddinLoad::Off);
    }

    #[test]
    fn disabled_items_blob_matches_the_dll_path() {
        let path = r"C:\Users\A\AppData\Local\OffTab\bin\offtab_addin.dll";
        let mut blob = vec![1, 0, 0, 0];
        blob.extend(
            path.to_uppercase()
                .encode_utf16()
                .flat_map(u16::to_le_bytes),
        );
        blob.extend([0, 0]);
        assert!(blob_mentions_path(&blob, path));
        assert!(!blob_mentions_path(&blob, r"C:\Other\x.dll"));
    }

    #[test]
    fn register_then_read_back_on_a_test_root() {
        let reg = Reg::test("register_read_back");
        reg.register(
            Bitness::X64,
            Path::new(r"C:\t\offtab_addin.dll"),
            Path::new(r"C:\t\offtab-setup.exe"),
            [true, false, true],
            1234,
        )
        .unwrap();
        assert_eq!(
            reg.installed_version().as_deref(),
            Some(env!("CARGO_PKG_VERSION"))
        );
        assert_eq!(reg.installed_bitness(), Some(Bitness::X64));
        assert_eq!(reg.addin_load(OfficeApp::Word, Bitness::X64), AddinLoad::On);
        assert_eq!(
            reg.addin_load(OfficeApp::Excel, Bitness::X64),
            AddinLoad::Off
        );
        reg.unregister();
        assert_eq!(reg.installed_version(), None);
        assert_eq!(
            reg.addin_load(OfficeApp::Word, Bitness::X64),
            AddinLoad::Missing
        );
        reg.wipe_test_root();
    }

    #[test]
    fn master_and_choices_default_on_and_round_trip() {
        let reg = Reg::test("master_choices");
        assert!(reg.master_enabled());
        assert_eq!(reg.remembered_choices(), [true; 3]);
        reg.set_master_enabled(false).unwrap();
        reg.remember_choices([false, true, false]).unwrap();
        assert!(!reg.master_enabled());
        assert_eq!(reg.remembered_choices(), [false, true, false]);
        reg.wipe_test_root();
    }

    #[test]
    fn load_behavior_2_reads_as_disabled_by_office_and_clearing_removes_only_ours() {
        let reg = Reg::test("disabled_items");
        let dll = Path::new(r"C:\t\OffTab\bin\offtab_addin.dll");

        let addin_key = reg.addin_key(OfficeApp::Word);
        set_reg_dword(&addin_key, "LoadBehavior", 2, KEY_WOW64_64KEY).unwrap();
        assert_eq!(
            reg.addin_load(OfficeApp::Word, Bitness::X64),
            AddinLoad::DisabledByOffice
        );
        reg.set_addin_load(OfficeApp::Word, true, Bitness::X64)
            .unwrap();
        assert_eq!(reg.addin_load(OfficeApp::Word, Bitness::X64), AddinLoad::On);

        let items = reg.path(r"Software\Microsoft\Office\16.0\Word\Resiliency\DisabledItems");
        set_reg_binary(&items, "ours", &utf16_blob(&dll.to_string_lossy()));
        set_reg_binary(&items, "foreign", &utf16_blob(r"C:\Other\foreign.dll"));

        assert_eq!(reg.clear_disabled_items(OfficeApp::Word, dll), 1);
        let left: Vec<String> = enum_binary_values(&items, KEY_WOW64_64KEY)
            .into_iter()
            .map(|(n, _)| n)
            .collect();
        assert_eq!(left, vec!["foreign".to_string()]);
        reg.wipe_test_root();
    }

    #[test]
    fn on_with_our_dll_in_disabled_items_reads_as_disabled_by_office() {
        let reg = Reg::test("effective_load");
        let dll = Path::new(r"C:\t\OffTab\bin\offtab_addin.dll");
        reg.register(
            Bitness::X64,
            dll,
            Path::new(r"C:\t\OffTab\bin\offtab-setup.exe"),
            [true, true, true],
            1,
        )
        .unwrap();
        assert_eq!(
            reg.effective_load(OfficeApp::Word, Bitness::X64, dll),
            AddinLoad::On
        );
        reg.put_disabled_item_for_test(OfficeApp::Word, "ours", dll);
        reg.put_disabled_item_for_test(
            OfficeApp::Excel,
            "foreign",
            Path::new(r"C:\Other\foreign.dll"),
        );
        assert!(reg.disabled_by_office(OfficeApp::Word, dll));
        assert_eq!(
            reg.effective_load(OfficeApp::Word, Bitness::X64, dll),
            AddinLoad::DisabledByOffice
        );
        assert_eq!(
            reg.effective_load(OfficeApp::Excel, Bitness::X64, dll),
            AddinLoad::On
        );
        reg.unregister();
        reg.wipe_test_root();
    }
}
