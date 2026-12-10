//! Đọc thông tin cửa sổ từ Office object model qua `IDispatch`
//! và Lưới an toàn lớp 1 (tự khôi phục style cửa sổ Office trong cùng tiến trình
//! khi `offtab.exe` chết bất thường).

use std::collections::HashSet;
use std::ffi::{c_void, OsString};
use std::os::windows::ffi::OsStringExt;
use std::path::{Path, PathBuf};

use offtab_core::app::AppKind;
use offtab_core::filter;
use offtab_core::style::{default_restored, needs_restore, WindowStyles};
use windows::core::{BOOL, BSTR, GUID, PCWSTR, PWSTR};
use windows::Win32::Foundation::{HMODULE, HWND, LPARAM, MAX_PATH};
use windows::Win32::Graphics::Dwm::{
    DwmGetWindowAttribute, DwmSetWindowAttribute, DWMWINDOWATTRIBUTE,
};
use windows::Win32::System::Com::{
    IDispatch, DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT, DISPPARAMS,
};
use windows::Win32::System::Ole::DISPID_PROPERTYPUT;

const LOCALE_USER_DEFAULT: u32 = 0x0400;
use windows::Win32::Foundation::{VARIANT_FALSE, VARIANT_TRUE};
use windows::Win32::System::LibraryLoader::GetModuleFileNameW;
use windows::Win32::System::Threading::GetCurrentProcessId;
use windows::Win32::System::Variant::{
    VariantClear, VARENUM, VARIANT, VARIANT_0_0, VT_BOOL, VT_BSTR, VT_BYREF, VT_DISPATCH, VT_I4,
    VT_INT,
};
use windows::Win32::UI::WindowsAndMessaging::{
    EnumWindows, GetClassNameW, GetPropW, GetWindowLongPtrW, GetWindowTextW,
    GetWindowThreadProcessId, IsWindow, IsWindowVisible, RemovePropW, SetWindowLongPtrW,
    SetWindowPos, ShowWindow, GWL_EXSTYLE, GWL_STYLE, SWP_FRAMECHANGED, SWP_NOACTIVATE, SWP_NOMOVE,
    SWP_NOSIZE, SWP_NOZORDER, SW_SHOW,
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
    let params = DISPPARAMS::default();
    let mut result = VARIANT::default();
    disp.Invoke(
        dispid,
        &GUID::zeroed(),
        LOCALE_USER_DEFAULT,
        DISPATCH_PROPERTYGET,
        &params,
        Some(&mut result),
        None,
        None,
    )
    .ok()?;
    Some(result)
}

pub(crate) unsafe fn get_item_dispatch(
    collection: &IDispatch,
    index_1_based: i32,
) -> Option<IDispatch> {
    item_dispatch(collection, variant_from_i32(index_1_based))
}

/// `collection.Item(name)` (e.g. `BuiltInDocumentProperties.Item("Author")`).
pub(crate) unsafe fn get_item_dispatch_by_name(
    collection: &IDispatch,
    name: &str,
) -> Option<IDispatch> {
    item_dispatch(collection, variant_from_str(name))
}

unsafe fn item_dispatch(collection: &IDispatch, mut arg: VARIANT) -> Option<IDispatch> {
    let Some(dispid) = get_dispid(collection, "Item") else {
        let _ = VariantClear(&mut arg);
        return None;
    };
    let params = DISPPARAMS {
        rgvarg: &mut arg,
        rgdispidNamedArgs: std::ptr::null_mut(),
        cArgs: 1,
        cNamedArgs: 0,
    };
    let mut result = VARIANT::default();
    // `Item` is a method on some collections (Word's `Documents`) and a property on others.
    let hr = collection.Invoke(
        dispid,
        &GUID::zeroed(),
        LOCALE_USER_DEFAULT,
        DISPATCH_METHOD | DISPATCH_PROPERTYGET,
        &params,
        Some(&mut result),
        None,
        None,
    );
    let _ = VariantClear(&mut arg);
    if hr.is_err() {
        return None;
    }
    let out = variant_to_dispatch(&result);
    let _ = VariantClear(&mut result);
    out
}

fn variant_from_str(value: &str) -> VARIANT {
    let mut v = VARIANT::default();
    unsafe {
        let inner: &mut VARIANT_0_0 = &mut v.Anonymous.Anonymous;
        inner.vt = VT_BSTR;
        inner.Anonymous.bstrVal = std::mem::ManuallyDrop::new(BSTR::from(value));
    }
    v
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

pub(crate) unsafe fn get_dispatch_prop(disp: &IDispatch, name: &str) -> Option<IDispatch> {
    let mut v = invoke_prop_get(disp, name)?;
    let out = variant_to_dispatch(&v);
    let _ = VariantClear(&mut v);
    out
}

pub(crate) unsafe fn get_i32_prop(disp: &IDispatch, name: &str) -> Option<i32> {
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

/// Reads a `VARIANT_BOOL` property (`VT_BOOL`); `None` on any COM failure.
pub(crate) unsafe fn get_bool_prop(disp: &IDispatch, name: &str) -> Option<bool> {
    let mut v = invoke_prop_get(disp, name)?;
    let inner = &v.Anonymous.Anonymous;
    let out = (inner.vt == VT_BOOL).then(|| inner.Anonymous.boolVal.as_bool());
    let _ = VariantClear(&mut v);
    out
}

/// Reads an indexed property that yields a `VARIANT_BOOL` (Word's `Selection.Information(n)`).
pub(crate) unsafe fn get_bool_prop_with_arg(
    disp: &IDispatch,
    name: &str,
    arg: i32,
) -> Option<bool> {
    let dispid = get_dispid(disp, name)?;
    let mut argv = variant_from_i32(arg);
    let params = DISPPARAMS {
        rgvarg: &mut argv,
        rgdispidNamedArgs: std::ptr::null_mut(),
        cArgs: 1,
        cNamedArgs: 0,
    };
    let mut result = VARIANT::default();
    disp.Invoke(
        dispid,
        &GUID::zeroed(),
        LOCALE_USER_DEFAULT,
        DISPATCH_PROPERTYGET,
        &params,
        Some(&mut result),
        None,
        None,
    )
    .ok()?;
    let inner = &result.Anonymous.Anonymous;
    let out = (inner.vt == VT_BOOL).then(|| inner.Anonymous.boolVal.as_bool());
    let _ = VariantClear(&mut result);
    out
}

/// Writes a `VARIANT_BOOL` property. Returns `false` on any COM failure.
pub(crate) unsafe fn put_bool_prop(disp: &IDispatch, name: &str, value: bool) -> bool {
    let Some(dispid) = get_dispid(disp, name) else {
        return false;
    };
    let mut arg = VARIANT::default();
    {
        let inner: &mut VARIANT_0_0 = &mut arg.Anonymous.Anonymous;
        inner.vt = VT_BOOL;
        inner.Anonymous.boolVal = if value { VARIANT_TRUE } else { VARIANT_FALSE };
    }
    let mut named = DISPID_PROPERTYPUT;
    let params = DISPPARAMS {
        rgvarg: &mut arg,
        rgdispidNamedArgs: &mut named,
        cArgs: 1,
        cNamedArgs: 1,
    };
    disp.Invoke(
        dispid,
        &GUID::zeroed(),
        LOCALE_USER_DEFAULT,
        DISPATCH_PROPERTYPUT,
        &params,
        None,
        None,
        None,
    )
    .is_ok()
}

/// Writes a string property. Returns `false` on any COM failure.
pub(crate) unsafe fn put_string_prop(disp: &IDispatch, name: &str, value: &str) -> bool {
    let Some(dispid) = get_dispid(disp, name) else {
        return false;
    };
    let mut arg = variant_from_str(value);
    let mut named = DISPID_PROPERTYPUT;
    let params = DISPPARAMS {
        rgvarg: &mut arg,
        rgdispidNamedArgs: &mut named,
        cArgs: 1,
        cNamedArgs: 1,
    };
    let ok = disp
        .Invoke(
            dispid,
            &GUID::zeroed(),
            LOCALE_USER_DEFAULT,
            DISPATCH_PROPERTYPUT,
            &params,
            None,
            None,
            None,
        )
        .is_ok();
    let _ = VariantClear(&mut arg);
    ok
}

pub(crate) unsafe fn get_string_prop(disp: &IDispatch, name: &str) -> Option<String> {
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

pub(crate) unsafe fn variant_to_dispatch(v: &VARIANT) -> Option<IDispatch> {
    let inner = &v.Anonymous.Anonymous;
    if inner.vt == VT_DISPATCH {
        inner.Anonymous.pdispVal.as_ref().cloned()
    } else if inner.vt == VARENUM(VT_DISPATCH.0 | VT_BYREF.0) {
        let pp = inner.Anonymous.ppdispVal;
        if pp.is_null() {
            None
        } else {
            (*pp).as_ref().cloned()
        }
    } else {
        None
    }
}

fn eq_ascii_utf16(wide: &[u16], ascii: &str) -> bool {
    wide.len() == ascii.len() && wide.iter().zip(ascii.bytes()).all(|(&w, b)| w == b as u16)
}

/// Lưới an toàn lớp 1 (thiết kế §10): khi pipe tới `offtab.exe` đứt bất thường,
/// khôi phục ngay style gốc cho mọi cửa sổ top-level thuộc tiến trình Office hiện tại
/// đang bị mất caption/viền.
pub fn restore_current_process_windows(app: AppKind) -> usize {
    struct Ctx {
        pid: u32,
        app: AppKind,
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
        if !eq_ascii_utf16(&class_buf[..len], ctx.class_name) {
            return BOOL(1);
        }

        let styles = WindowStyles {
            style: GetWindowLongPtrW(hwnd, GWL_STYLE) as u32,
            ex_style: GetWindowLongPtrW(hwnd, GWL_EXSTYLE) as u32,
        };
        let stripped = needs_restore(styles);
        if !stripped && !has_managed_mark(hwnd) {
            return BOOL(1);
        }
        set_managed_mark_off(hwnd);

        if stripped {
            // Left by an older OffTab that removed the caption / frame.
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
        }
        // A hidden window is only shown when it holds a document: Word parks closed
        // documents' windows hidden in an internal pool, and showing one leaves a visible
        // zombie window that keeps Word from exiting.
        let mut title_buf = [0u16; 512];
        let n = GetWindowTextW(hwnd, &mut title_buf).max(0) as usize;
        let title = String::from_utf16_lossy(&title_buf[..n]);
        let holds_document =
            filter::extract_document_name(&title, ctx.app).is_some_and(|d| !d.is_empty());
        if IsWindowVisible(hwnd).as_bool() || holds_document {
            let _ = ShowWindow(hwnd, SW_SHOW);
        }
        ctx.restored += 1;
        BOOL(1)
    }

    // Never leave a cloaked (invisible) document behind when the host is gone.
    uncloak_all_process_windows(app);
    let mut ctx = Ctx {
        pid: unsafe { GetCurrentProcessId() },
        app,
        class_name: app.window_class(),
        restored: 0,
    };
    unsafe {
        let _ = EnumWindows(Some(enum_proc), LPARAM(&mut ctx as *mut Ctx as isize));
    }
    ctx.restored
}

/// True when `hwnd` carries OffTab's managed-window mark (the host sets it on adoption).
pub(crate) fn has_managed_mark(hwnd: HWND) -> bool {
    let name = windows::core::HSTRING::from(offtab_core::style::MANAGED_PROP);
    // SAFETY: read-only property lookup; a stale handle just returns null.
    !unsafe { GetPropW(hwnd, &name) }.0.is_null()
}

/// The size of `hwnd`'s tab group, read off the managed mark (0 when unmarked). A mark set by an
/// older host counts as a group of one.
pub(crate) fn managed_group_size(hwnd: HWND) -> usize {
    let name = windows::core::HSTRING::from(offtab_core::style::MANAGED_PROP);
    // SAFETY: read-only property lookup; a stale handle just returns null.
    let value = unsafe { GetPropW(hwnd, &name) }.0 as usize;
    offtab_core::style::group_size_from_mark(value)
}

fn set_managed_mark_off(hwnd: HWND) {
    let name = windows::core::HSTRING::from(offtab_core::style::MANAGED_PROP);
    // SAFETY: property removal on a (possibly stale) handle; failure is harmless.
    let _ = unsafe { RemovePropW(hwnd, &name) };
}

/// True when OffTab manages `hwnd`: it carries the managed mark, or it lost the caption /
/// frame the way an older OffTab left managed windows.
pub(crate) fn is_managed_window(hwnd: HWND) -> bool {
    // SAFETY: read-only style queries on a (possibly stale) handle.
    let styles = unsafe {
        WindowStyles {
            style: GetWindowLongPtrW(hwnd, GWL_STYLE) as u32,
            ex_style: GetWindowLongPtrW(hwnd, GWL_EXSTYLE) as u32,
        }
    };
    has_managed_mark(hwnd) || needs_restore(styles)
}

#[allow(dead_code)]
fn _keep_pwstr_import(_: PWSTR) {}

const DWMWA_CLOAK: i32 = 13;
const DWMWA_CLOAKED: i32 = 14;
/// `DWMWA_CLOAKED` bit meaning "cloaked by the owning app" (as opposed to the Shell cloaking
/// windows on another virtual desktop, which must never be touched).
const DWM_CLOAKED_APP: u32 = 0x1;

/// Cloaks or uncloaks `hwnd`. Only succeeds for windows of the calling process.
pub fn set_cloak(hwnd: HWND, cloak: bool) -> bool {
    let value: BOOL = cloak.into();
    // SAFETY: `value` lives for the call; DWM copies the 4-byte attribute value.
    unsafe {
        DwmSetWindowAttribute(
            hwnd,
            DWMWINDOWATTRIBUTE(DWMWA_CLOAK),
            &value as *const BOOL as *const c_void,
            std::mem::size_of::<BOOL>() as u32,
        )
        .is_ok()
    }
}

fn is_app_cloaked(hwnd: HWND) -> bool {
    let mut cloaked = 0u32;
    // SAFETY: `cloaked` is a valid 4-byte out buffer for the duration of the call.
    let ok = unsafe {
        DwmGetWindowAttribute(
            hwnd,
            DWMWINDOWATTRIBUTE(DWMWA_CLOAKED),
            &mut cloaked as *mut u32 as *mut c_void,
            std::mem::size_of::<u32>() as u32,
        )
        .is_ok()
    };
    ok && cloaked & DWM_CLOAKED_APP != 0
}

/// Uncloaks every app-cloaked top-level `app` window of this process. Safe to call any
/// number of times; returns how many windows were made visible again.
pub fn uncloak_all_process_windows(app: AppKind) -> usize {
    struct Ctx {
        pid: u32,
        class_name: &'static str,
        uncloaked: usize,
    }

    unsafe extern "system" fn enum_proc(hwnd: HWND, lparam: LPARAM) -> BOOL {
        let ctx = &mut *(lparam.0 as *mut Ctx);
        let mut win_pid = 0u32;
        GetWindowThreadProcessId(hwnd, Some(&mut win_pid));
        if win_pid != ctx.pid {
            return BOOL(1);
        }
        let mut class_buf = [0u16; 64];
        let len = GetClassNameW(hwnd, &mut class_buf) as usize;
        if !eq_ascii_utf16(&class_buf[..len], ctx.class_name) {
            return BOOL(1);
        }
        if is_app_cloaked(hwnd) && set_cloak(hwnd, false) {
            ctx.uncloaked += 1;
        }
        BOOL(1)
    }

    let mut ctx = Ctx {
        pid: unsafe { GetCurrentProcessId() },
        class_name: app.window_class(),
        uncloaked: 0,
    };
    unsafe {
        let _ = EnumWindows(Some(enum_proc), LPARAM(&mut ctx as *mut Ctx as isize));
    }
    ctx.uncloaked
}

/// Removes Windows 11's rounded corners and 1px DWM border from Office document windows of
/// this process while OffTab manages them (caption stripped), so their left/right edges sit
/// flush and square under the tab strip. Reverts both attributes when a window is released.
/// Must run inside the Office process: DWM only accepts these attributes from the owner process.
pub struct DwmChrome {
    app: AppKind,
    flattened: HashSet<isize>,
    managed_scratch: Vec<isize>,
    released_scratch: Vec<isize>,
}

const DWMWA_WINDOW_CORNER_PREFERENCE: i32 = 33;
const DWMWA_BORDER_COLOR: i32 = 34;
const DWMWCP_DEFAULT: u32 = 0;
const DWMWCP_DONOTROUND: u32 = 1;
const DWMWA_COLOR_DEFAULT: u32 = 0xFFFF_FFFF;
const DWMWA_COLOR_NONE: u32 = 0xFFFF_FFFE;

fn set_dwm_u32(hwnd: HWND, attr: i32, value: u32) {
    // SAFETY: `value` lives for the call; DWM copies the 4-byte attribute value.
    unsafe {
        let _ = DwmSetWindowAttribute(
            hwnd,
            DWMWINDOWATTRIBUTE(attr),
            &value as *const u32 as *const c_void,
            std::mem::size_of::<u32>() as u32,
        );
    }
}

impl DwmChrome {
    pub fn new(app: AppKind) -> Self {
        Self {
            app,
            flattened: HashSet::new(),
            managed_scratch: Vec::new(),
            released_scratch: Vec::new(),
        }
    }

    /// Flattens newly managed windows and reverts released ones with zero steady-state allocations.
    pub fn sync(&mut self) {
        struct Ctx<'a> {
            pid: u32,
            class_name: &'static str,
            managed: &'a mut Vec<isize>,
        }

        unsafe extern "system" fn enum_proc(hwnd: HWND, lparam: LPARAM) -> BOOL {
            let ctx = &mut *(lparam.0 as *mut Ctx<'_>);
            let mut win_pid = 0u32;
            GetWindowThreadProcessId(hwnd, Some(&mut win_pid));
            if win_pid != ctx.pid {
                return BOOL(1);
            }
            let mut class_buf = [0u16; 64];
            let len = GetClassNameW(hwnd, &mut class_buf) as usize;
            if !eq_ascii_utf16(&class_buf[..len], ctx.class_name) {
                return BOOL(1);
            }
            if is_managed_window(hwnd) {
                ctx.managed.push(hwnd.0 as isize);
            }
            BOOL(1)
        }

        self.managed_scratch.clear();
        let mut ctx = Ctx {
            pid: unsafe { GetCurrentProcessId() },
            class_name: self.app.window_class(),
            managed: &mut self.managed_scratch,
        };
        unsafe {
            let _ = EnumWindows(Some(enum_proc), LPARAM(&mut ctx as *mut Ctx<'_> as isize));
        }

        for &raw in &self.managed_scratch {
            if self.flattened.insert(raw) {
                let hwnd = HWND(raw as *mut c_void);
                set_dwm_u32(hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, DWMWCP_DONOTROUND);
                set_dwm_u32(hwnd, DWMWA_BORDER_COLOR, DWMWA_COLOR_NONE);
            }
        }
        self.released_scratch.clear();
        for &raw in &self.flattened {
            if !self.managed_scratch.contains(&raw) {
                self.released_scratch.push(raw);
            }
        }
        for raw in self.released_scratch.drain(..) {
            self.flattened.remove(&raw);
            let hwnd = HWND(raw as *mut c_void);
            if unsafe { IsWindow(Some(hwnd)).as_bool() } {
                set_dwm_u32(hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, DWMWCP_DEFAULT);
                set_dwm_u32(hwnd, DWMWA_BORDER_COLOR, DWMWA_COLOR_DEFAULT);
                // A window OffTab released must never stay invisible.
                if is_app_cloaked(hwnd) {
                    set_cloak(hwnd, false);
                }
            }
        }
    }
}

impl Drop for DwmChrome {
    fn drop(&mut self) {
        for raw in self.flattened.drain() {
            let hwnd = HWND(raw as *mut c_void);
            if unsafe { IsWindow(Some(hwnd)).as_bool() } {
                set_dwm_u32(hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, DWMWCP_DEFAULT);
                set_dwm_u32(hwnd, DWMWA_BORDER_COLOR, DWMWA_COLOR_DEFAULT);
                // A window OffTab released must never stay invisible.
                if is_app_cloaked(hwnd) {
                    set_cloak(hwnd, false);
                }
            }
        }
    }
}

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
