//! Đọc thông tin cửa sổ từ Office object model qua `IDispatch`
//! và Lưới an toàn lớp 1 (tự khôi phục style cửa sổ Office trong cùng tiến trình
//! khi `offtab.exe` chết bất thường).

use std::ffi::{c_void, OsString};
use std::os::windows::ffi::OsStringExt;
use std::path::{Path, PathBuf};

use offtab_core::app::AppKind;
use offtab_core::style::{default_restored, needs_restore, WindowStyles};
use windows::core::{BOOL, BSTR, GUID, PCWSTR, PWSTR};
use windows::Win32::Foundation::{HMODULE, HWND, LPARAM, MAX_PATH};
use windows::Win32::System::Com::{IDispatch, DISPATCH_PROPERTYGET, DISPPARAMS};

const LOCALE_USER_DEFAULT: u32 = 0x0400;
use windows::Win32::System::LibraryLoader::GetModuleFileNameW;
use windows::Win32::System::Threading::GetCurrentProcessId;
use windows::Win32::System::Variant::{
    VariantClear, VARIANT, VARIANT_0_0, VT_BSTR, VT_DISPATCH, VT_I4, VT_INT,
};
use windows::Win32::UI::WindowsAndMessaging::{
    EnumWindows, GetClassNameW, GetWindowLongPtrW, GetWindowThreadProcessId, IsWindow,
    SetWindowLongPtrW, SetWindowPos, ShowWindow, GWL_EXSTYLE, GWL_STYLE, SWP_FRAMECHANGED,
    SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE, SWP_NOZORDER, SW_SHOW,
};

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct OfficeWindowInfo {
    pub hwnd: isize,
    pub title: String,
    pub path: Option<String>,
}

/// Nhận diện ứng dụng Office từ tên file thực thi.
pub fn app_from_exe_name(file_name: &str) -> Option<AppKind> {
    let lower = file_name.to_ascii_lowercase();
    match lower.as_str() {
        "winword.exe" => Some(AppKind::Word),
        "excel.exe" => Some(AppKind::Excel),
        "powerpnt.exe" => Some(AppKind::PowerPoint),
        _ => None,
    }
}

/// Đọc tên tiến trình hiện tại (`WINWORD.EXE` / `EXCEL.EXE` / `POWERPNT.EXE`).
pub fn detect_current_app() -> Option<AppKind> {
    let exe_path = module_file_path(None)?;
    let name = exe_path.file_name()?.to_str()?;
    app_from_exe_name(name)
}

/// Trả về đường dẫn `offtab.exe` nằm cùng thư mục với `offtab_addin.dll`.
pub fn dll_sibling_host_path(dll_hmodule: usize) -> Option<PathBuf> {
    let hmod = if dll_hmodule == 0 {
        None
    } else {
        Some(HMODULE(dll_hmodule as *mut c_void))
    };
    let dll_path = module_file_path(hmod)?;
    let dir = dll_path.parent()?;
    Some(dir.join("offtab.exe"))
}

fn module_file_path(hmodule: Option<HMODULE>) -> Option<PathBuf> {
    let mut buf = vec![0u16; MAX_PATH as usize * 2];
    let len = unsafe { GetModuleFileNameW(hmodule, &mut buf) } as usize;
    if len == 0 || len >= buf.len() {
        return None;
    }
    Some(PathBuf::from(OsString::from_wide(&buf[..len])))
}

/// Lấy danh sách cửa sổ tài liệu đang mở từ `Application` (`IDispatch`) của Office.
/// Luôn thất bại mềm (trả danh sách rỗng nếu bất kỳ lời gọi COM nào lỗi).
///
/// # Safety
/// `app_dispatch` phải là con trỏ `IDispatch` hợp lệ của Office hoặc null.
pub unsafe fn query_open_windows(app_dispatch: *mut c_void, app: AppKind) -> Vec<OfficeWindowInfo> {
    if app_dispatch.is_null() {
        return Vec::new();
    }
    let Some(app_disp) = dispatch_from_raw(app_dispatch) else {
        return Vec::new();
    };
    let Some(windows_disp) = get_dispatch_prop(&app_disp, "Windows") else {
        return Vec::new();
    };
    let Some(count) = get_i32_prop(&windows_disp, "Count") else {
        return Vec::new();
    };
    if count <= 0 {
        return Vec::new();
    }

    let mut result = Vec::new();
    for index in 1..=count.min(256) {
        let Some(win_disp) = get_item_dispatch(&windows_disp, index) else {
            continue;
        };
        let Some(hwnd_i32) = get_i32_prop(&win_disp, "Hwnd") else {
            continue;
        };
        if hwnd_i32 == 0 {
            continue;
        }
        let hwnd = hwnd_i32 as isize;
        let title = get_string_prop(&win_disp, "Caption").unwrap_or_default();
        let path = query_window_document_path(&win_disp, app);
        result.push(OfficeWindowInfo { hwnd, title, path });
    }
    result
}

unsafe fn query_window_document_path(win_disp: &IDispatch, app: AppKind) -> Option<String> {
    let doc_prop = match app {
        AppKind::Word => "Document",
        AppKind::Excel => "Parent",
        AppKind::PowerPoint => "Presentation",
    };
    let doc_disp = get_dispatch_prop(win_disp, doc_prop)?;
    let full = get_string_prop(&doc_disp, "FullName")?;
    if full.is_empty() || !Path::new(&full).is_absolute() {
        None
    } else {
        Some(full)
    }
}

unsafe fn dispatch_from_raw(raw: *mut c_void) -> Option<IDispatch> {
    use windows::core::Interface;
    let borrowed = std::mem::ManuallyDrop::new(IDispatch::from_raw(raw));
    Some((*borrowed).clone())
}

unsafe fn get_dispid(disp: &IDispatch, name: &str) -> Option<i32> {
    let mut wide: Vec<u16> = name.encode_utf16().chain(std::iter::once(0)).collect();
    let name_ptr = PCWSTR(wide.as_mut_ptr());
    let mut dispid = 0i32;
    disp.GetIDsOfNames(
        &GUID::zeroed(),
        &name_ptr as *const PCWSTR,
        1,
        LOCALE_USER_DEFAULT,
        &mut dispid,
    )
    .ok()?;
    Some(dispid)
}

unsafe fn invoke_prop_get(disp: &IDispatch, name: &str) -> Option<VARIANT> {
    let dispid = get_dispid(disp, name)?;
    let mut params = DISPPARAMS::default();
    let mut result = VARIANT::default();
    disp.Invoke(
        dispid,
        &GUID::zeroed(),
        LOCALE_USER_DEFAULT,
        DISPATCH_PROPERTYGET,
        &mut params,
        Some(&mut result),
        None,
        None,
    )
    .ok()?;
    Some(result)
}

unsafe fn get_item_dispatch(collection: &IDispatch, index_1_based: i32) -> Option<IDispatch> {
    let dispid = get_dispid(collection, "Item")?;
    let mut arg = variant_from_i32(index_1_based);
    let mut params = DISPPARAMS {
        rgvarg: &mut arg,
        rgdispidNamedArgs: std::ptr::null_mut(),
        cArgs: 1,
        cNamedArgs: 0,
    };
    let mut result = VARIANT::default();
    let hr = collection.Invoke(
        dispid,
        &GUID::zeroed(),
        LOCALE_USER_DEFAULT,
        DISPATCH_PROPERTYGET,
        &mut params,
        Some(&mut result),
        None,
        None,
    );
    if hr.is_err() {
        return None;
    }
    let out = variant_to_dispatch(&result);
    let _ = VariantClear(&mut result);
    out
}

fn variant_from_i32(value: i32) -> VARIANT {
    let mut v = VARIANT::default();
    unsafe {
        let inner: &mut VARIANT_0_0 = &mut v.Anonymous.Anonymous;
        inner.vt = VT_I4;
        inner.Anonymous.lVal = value;
    }
    v
}

unsafe fn get_dispatch_prop(disp: &IDispatch, name: &str) -> Option<IDispatch> {
    let mut v = invoke_prop_get(disp, name)?;
    let out = variant_to_dispatch(&v);
    let _ = VariantClear(&mut v);
    out
}

unsafe fn get_i32_prop(disp: &IDispatch, name: &str) -> Option<i32> {
    let mut v = invoke_prop_get(disp, name)?;
    let inner = &v.Anonymous.Anonymous;
    let out = if inner.vt == VT_I4 {
        Some(inner.Anonymous.lVal)
    } else if inner.vt == VT_INT {
        Some(inner.Anonymous.intVal)
    } else {
        None
    };
    let _ = VariantClear(&mut v);
    out
}

unsafe fn get_string_prop(disp: &IDispatch, name: &str) -> Option<String> {
    let mut v = invoke_prop_get(disp, name)?;
    let inner = &v.Anonymous.Anonymous;
    let out = if inner.vt == VT_BSTR {
        let bstr: &BSTR = &inner.Anonymous.bstrVal;
        Some(bstr.to_string())
    } else {
        None
    };
    let _ = VariantClear(&mut v);
    out
}

unsafe fn variant_to_dispatch(v: &VARIANT) -> Option<IDispatch> {
    let inner = &v.Anonymous.Anonymous;
    if inner.vt == VT_DISPATCH {
        inner.Anonymous.pdispVal.as_ref().cloned()
    } else {
        None
    }
}

/// Lưới an toàn lớp 1 (thiết kế §10): khi pipe tới `offtab.exe` đứt bất thường,
/// khôi phục ngay style gốc cho mọi cửa sổ top-level thuộc tiến trình Office hiện tại
/// đang bị mất caption/viền.
pub fn restore_current_process_windows(app: AppKind) -> usize {
    struct Ctx {
        pid: u32,
        class_name: &'static str,
        restored: usize,
    }

    unsafe extern "system" fn enum_proc(hwnd: HWND, lparam: LPARAM) -> BOOL {
        let ctx = &mut *(lparam.0 as *mut Ctx);
        if !IsWindow(Some(hwnd)).as_bool() {
            return BOOL(1);
        }
        let mut win_pid = 0u32;
        GetWindowThreadProcessId(hwnd, Some(&mut win_pid));
        if win_pid != ctx.pid {
            return BOOL(1);
        }

        let mut class_buf = [0u16; 128];
        let len = GetClassNameW(hwnd, &mut class_buf) as usize;
        let class = String::from_utf16_lossy(&class_buf[..len]);
        if class != ctx.class_name {
            return BOOL(1);
        }

        let styles = WindowStyles {
            style: GetWindowLongPtrW(hwnd, GWL_STYLE) as u32,
            ex_style: GetWindowLongPtrW(hwnd, GWL_EXSTYLE) as u32,
        };
        if !needs_restore(styles) {
            return BOOL(1);
        }

        let restored = default_restored(styles);
        SetWindowLongPtrW(hwnd, GWL_STYLE, restored.style as _);
        SetWindowLongPtrW(hwnd, GWL_EXSTYLE, restored.ex_style as _);
        let _ = SetWindowPos(
            hwnd,
            None,
            0,
            0,
            0,
            0,
            SWP_FRAMECHANGED | SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE,
        );
        let _ = ShowWindow(hwnd, SW_SHOW);
        ctx.restored += 1;
        BOOL(1)
    }

    let mut ctx = Ctx {
        pid: unsafe { GetCurrentProcessId() },
        class_name: app.window_class(),
        restored: 0,
    };
    unsafe {
        let _ = EnumWindows(Some(enum_proc), LPARAM(&mut ctx as *mut Ctx as isize));
    }
    ctx.restored
}

#[allow(dead_code)]
fn _keep_pwstr_import(_: PWSTR) {}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn detects_office_apps_case_insensitively() {
        assert_eq!(app_from_exe_name("WINWORD.EXE"), Some(AppKind::Word));
        assert_eq!(app_from_exe_name("winword.exe"), Some(AppKind::Word));
        assert_eq!(app_from_exe_name("EXCEL.EXE"), Some(AppKind::Excel));
        assert_eq!(app_from_exe_name("POWERPNT.EXE"), Some(AppKind::PowerPoint));
        assert_eq!(app_from_exe_name("notepad.exe"), None);
    }
}
