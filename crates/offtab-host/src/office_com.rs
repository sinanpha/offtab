//! Short-lived STA COM Automation helpers for running Microsoft Office instances.
//!
//! Runs exclusively on short-lived helper threads and drops/clears every COM interface and
//! `VARIANT` before calling `CoUninitialize()`, so `offtab.exe` NEVER holds long-lived COM
//! references that could block `WINWORD.EXE` / `EXCEL.EXE` / `POWERPNT.EXE` from exiting.

use std::collections::BTreeSet;
use std::path::Path;
use std::sync::mpsc::{self, Receiver, Sender};
use std::sync::{Arc, Mutex};
use std::time::Duration;

use offtab_core::app::AppKind;
use windows::core::{w, IUnknown, Interface, GUID, PCWSTR};
use windows::Win32::Foundation::{LPARAM, WPARAM};
use windows::Win32::System::Com::{
    CLSIDFromProgID, CoInitializeEx, CoUninitialize, IDispatch, COINIT_APARTMENTTHREADED,
    DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPPARAMS,
};
use windows::Win32::System::Ole::GetActiveObject;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::System::Variant::{
    VariantClear, VARIANT, VARIANT_0_0, VT_BSTR, VT_DISPATCH, VT_I4, VT_INT,
};
use windows::Win32::UI::Shell::ShellExecuteW;
use windows::Win32::UI::WindowsAndMessaging::{PostThreadMessageW, SW_SHOWNORMAL, WM_APP};

/// Posted to the host UI thread whenever an async COM path-resolution batch is ready.
pub const WM_APP_COM_WAKE: u32 = WM_APP + 3;

const LOCALE_USER_DEFAULT: u32 = 0x0400;

/// Window metadata resolved from a running Office `Application.Windows` collection.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct ResolvedWindow {
    pub hwnd: isize,
    pub title: String,
    pub path: Option<String>,
}

/// Coalesced background resolver that fetches real `FullName` paths from running Office
/// instances after new windows appear or titles change (e.g. `Save As`), without holding
/// persistent COM references inside Office or blocking the UI thread.
pub struct PathResolver {
    tx: Sender<(AppKind, Vec<ResolvedWindow>)>,
    rx: Receiver<(AppKind, Vec<ResolvedWindow>)>,
    in_flight: Arc<Mutex<BTreeSet<AppKind>>>,
    wake_tid: u32,
}

impl PathResolver {
    pub fn new() -> Self {
        let (tx, rx) = mpsc::channel();
        // SAFETY: always returns the calling UI thread's ID.
        let wake_tid = unsafe { GetCurrentThreadId() };
        Self {
            tx,
            rx,
            in_flight: Arc::new(Mutex::new(BTreeSet::new())),
            wake_tid,
        }
    }

    /// Requests a coalesced async path lookup for `app`. At most one lookup per `AppKind`
    /// runs at a time so rapid title/show events never spawn thread storms.
    pub fn request(&self, app: AppKind) {
        let inserted = self
            .in_flight
            .lock()
            .map(|mut set| set.insert(app))
            .unwrap_or(false);
        if !inserted {
            return;
        }
        let tx = self.tx.clone();
        let in_flight = Arc::clone(&self.in_flight);
        let wake_tid = self.wake_tid;
        let spawned = std::thread::Builder::new()
            .name("offtab-com-paths".into())
            .spawn(move || {
                // Brief settle beat lets Office finish wiring the new document into its object model.
                std::thread::sleep(Duration::from_millis(60));
                let windows = query_running_windows(app);
                if let Ok(mut set) = in_flight.lock() {
                    set.remove(&app);
                }
                if !windows.is_empty() && tx.send((app, windows)).is_ok() {
                    // SAFETY: wakes the host UI thread's GetMessageW loop immediately.
                    let _ = unsafe {
                        PostThreadMessageW(wake_tid, WM_APP_COM_WAKE, WPARAM(0), LPARAM(0))
                    };
                }
            });
        if spawned.is_err() {
            if let Ok(mut set) = self.in_flight.lock() {
                set.remove(&app);
            }
        }
    }

    pub fn drain(&self) -> Vec<(AppKind, Vec<ResolvedWindow>)> {
        self.rx.try_iter().collect()
    }
}

pub(crate) fn new_tab_command(app: AppKind) -> (&'static str, Option<&'static str>) {
    match app {
        AppKind::Word => ("winword.exe", Some("/w")),
        AppKind::Excel => ("excel.exe", None),
        AppKind::PowerPoint => ("powerpnt.exe", None),
    }
}

pub(crate) fn office_com_new_doc_spec(app: AppKind) -> (&'static str, &'static str) {
    match app {
        AppKind::Word => ("Word.Application", "Documents"),
        AppKind::Excel => ("Excel.Application", "Workbooks"),
        AppKind::PowerPoint => ("PowerPoint.Application", "Presentations"),
    }
}

pub(crate) fn office_com_doc_prop(app: AppKind) -> &'static str {
    match app {
        AppKind::Word => "Document",
        AppKind::Excel => "Parent",
        AppKind::PowerPoint => "Presentation",
    }
}

/// HRESULTs returned by Office Automation when a modal dialog or in-cell editor is active.
/// In those states we should not spawn a duplicate Office process via `ShellExecuteW`.
pub(crate) fn is_office_busy_hresult(code: i32) -> bool {
    const RPC_E_CALL_REJECTED: i32 = 0x8001_0001_u32 as i32;
    const RPC_E_SERVERCALL_RETRYLATER: i32 = 0x8001_010A_u32 as i32;
    const VBA_E_IGNORE: i32 = 0x800A_C472_u32 as i32;
    matches!(
        code,
        RPC_E_CALL_REJECTED | RPC_E_SERVERCALL_RETRYLATER | VBA_E_IGNORE
    )
}

/// Opens a new blank document/workbook/presentation on a short-lived background thread via
/// Office COM (`Documents.Add` / `Workbooks.Add` / `Presentations.Add`), falling back to
/// `ShellExecuteW` if no active Office Automation server is registered in the ROT.
pub fn spawn_new_document(app: AppKind) {
    let spawned = std::thread::Builder::new()
        .name("offtab-new-tab".into())
        .spawn(move || match try_com_new_document(app) {
            Ok(()) => {}
            Err(code) if is_office_busy_hresult(code) => {}
            Err(_) => shell_execute_new_document(app),
        });
    if spawned.is_err() {
        shell_execute_new_document(app);
    }
}

/// Queries all open document windows (HWND, caption, absolute `FullName` path) from the
/// running Office instance for `app`. Always releases every COM reference before returning.
pub fn query_running_windows(app: AppKind) -> Vec<ResolvedWindow> {
    // SAFETY: short-lived STA COM init on helper thread, paired with CoUninitialize below.
    let co_init_ok = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) }.is_ok();
    let result = (|| -> Vec<ResolvedWindow> {
        let (prog_id, _) = office_com_new_doc_spec(app);
        let prog_w: Vec<u16> = prog_id.encode_utf16().chain(std::iter::once(0)).collect();
        // SAFETY: valid ProgID; every COM object & VARIANT is dropped/cleared inside this scope.
        unsafe {
            let Ok(clsid) = CLSIDFromProgID(PCWSTR(prog_w.as_ptr())) else {
                return Vec::new();
            };
            let mut unk: Option<IUnknown> = None;
            if GetActiveObject(&clsid, None, &mut unk).is_err() {
                return Vec::new();
            }
            let Some(app_disp) = unk.and_then(|u| u.cast::<IDispatch>().ok()) else {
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

            let doc_prop = office_com_doc_prop(app);
            let mut out = Vec::with_capacity((count.min(256)) as usize);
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
                let title = get_string_prop(&win_disp, "Caption").unwrap_or_default();
                let path = get_dispatch_prop(&win_disp, doc_prop)
                    .and_then(|doc_disp| get_string_prop(&doc_disp, "FullName"))
                    .filter(|full| !full.is_empty() && Path::new(full).is_absolute());
                out.push(ResolvedWindow {
                    hwnd: hwnd_i32 as isize,
                    title,
                    path,
                });
            }
            out
        }
    })();
    if co_init_ok {
        // SAFETY: all COM objects above have been dropped before uninitializing this thread's STA.
        unsafe { CoUninitialize() };
    }
    result
}

fn try_com_new_document(app: AppKind) -> Result<(), i32> {
    // SAFETY: short-lived STA COM init on a dedicated helper thread, paired with CoUninitialize.
    let co_init_ok = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) }.is_ok();
    let result = (|| -> Result<(), i32> {
        let (prog_id, collection_prop) = office_com_new_doc_spec(app);
        let prog_w: Vec<u16> = prog_id.encode_utf16().chain(std::iter::once(0)).collect();
        // SAFETY: valid null-terminated ProgID; all COM interfaces are dropped before CoUninitialize.
        unsafe {
            let clsid = CLSIDFromProgID(PCWSTR(prog_w.as_ptr())).map_err(|e| e.code().0)?;
            let mut unk: Option<IUnknown> = None;
            GetActiveObject(&clsid, None, &mut unk).map_err(|e| e.code().0)?;
            let app_disp: IDispatch = unk.ok_or(-1)?.cast().map_err(|e| e.code().0)?;

            let prop_dispid = com_get_dispid(&app_disp, collection_prop)?;
            let mut params = DISPPARAMS::default();
            let mut col_var = VARIANT::default();
            let get_res = app_disp.Invoke(
                prop_dispid,
                &GUID::zeroed(),
                LOCALE_USER_DEFAULT,
                DISPATCH_PROPERTYGET,
                &mut params,
                Some(&mut col_var),
                None,
                None,
            );
            let col_disp = if get_res.is_ok() {
                variant_to_dispatch(&col_var)
            } else {
                None
            };
            let _ = VariantClear(&mut col_var);
            get_res.map_err(|e| e.code().0)?;
            let col_disp = col_disp.ok_or(-1)?;

            let add_dispid = com_get_dispid(&col_disp, "Add")?;
            let mut add_params = DISPPARAMS::default();
            let mut add_res = VARIANT::default();
            let invoke_res = col_disp.Invoke(
                add_dispid,
                &GUID::zeroed(),
                LOCALE_USER_DEFAULT,
                DISPATCH_METHOD,
                &mut add_params,
                Some(&mut add_res),
                None,
                None,
            );
            let _ = VariantClear(&mut add_res);
            invoke_res.map_err(|e| e.code().0)?;
            Ok(())
        }
    })();
    if co_init_ok {
        // SAFETY: all COM objects above have been dropped before uninitializing this thread's STA.
        unsafe { CoUninitialize() };
    }
    result
}

fn shell_execute_new_document(app: AppKind) {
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

unsafe fn com_get_dispid(disp: &IDispatch, name: &str) -> Result<i32, i32> {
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
    .map_err(|e| e.code().0)?;
    Ok(dispid)
}

unsafe fn invoke_prop_get(disp: &IDispatch, name: &str) -> Option<VARIANT> {
    let dispid = com_get_dispid(disp, name).ok()?;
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
    let dispid = com_get_dispid(collection, "Item").ok()?;
    let mut arg = VARIANT::default();
    {
        let inner: &mut VARIANT_0_0 = &mut arg.Anonymous.Anonymous;
        inner.vt = VT_I4;
        inner.Anonymous.lVal = index_1_based;
    }
    let mut params = DISPPARAMS {
        rgvarg: &mut arg,
        cArgs: 1,
        ..Default::default()
    };
    let mut result = VARIANT::default();
    let ok = collection
        .Invoke(
            dispid,
            &GUID::zeroed(),
            LOCALE_USER_DEFAULT,
            DISPATCH_METHOD | DISPATCH_PROPERTYGET,
            &mut params,
            Some(&mut result),
            None,
            None,
        )
        .is_ok();
    let out = if ok {
        variant_to_dispatch(&result)
    } else {
        None
    };
    let _ = VariantClear(&mut result);
    out
}

unsafe fn get_dispatch_prop(disp: &IDispatch, name: &str) -> Option<IDispatch> {
    let mut var = invoke_prop_get(disp, name)?;
    let out = variant_to_dispatch(&var);
    let _ = VariantClear(&mut var);
    out
}

unsafe fn get_i32_prop(disp: &IDispatch, name: &str) -> Option<i32> {
    let mut var = invoke_prop_get(disp, name)?;
    let inner = &var.Anonymous.Anonymous;
    let val = if inner.vt == VT_I4 {
        Some(inner.Anonymous.lVal)
    } else if inner.vt == VT_INT {
        Some(inner.Anonymous.intVal)
    } else {
        None
    };
    let _ = VariantClear(&mut var);
    val
}

unsafe fn get_string_prop(disp: &IDispatch, name: &str) -> Option<String> {
    let mut var = invoke_prop_get(disp, name)?;
    let inner = &var.Anonymous.Anonymous;
    let out = if inner.vt == VT_BSTR {
        Some(inner.Anonymous.bstrVal.to_string())
    } else {
        None
    };
    let _ = VariantClear(&mut var);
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn new_tab_command_matches_each_office_app() {
        assert_eq!(new_tab_command(AppKind::Word), ("winword.exe", Some("/w")));
        assert_eq!(new_tab_command(AppKind::Excel), ("excel.exe", None));
        assert_eq!(new_tab_command(AppKind::PowerPoint), ("powerpnt.exe", None));
    }

    #[test]
    fn office_com_specs_and_busy_hresults_match_all_three_apps() {
        assert_eq!(
            office_com_new_doc_spec(AppKind::Word),
            ("Word.Application", "Documents")
        );
        assert_eq!(
            office_com_new_doc_spec(AppKind::Excel),
            ("Excel.Application", "Workbooks")
        );
        assert_eq!(
            office_com_new_doc_spec(AppKind::PowerPoint),
            ("PowerPoint.Application", "Presentations")
        );
        assert_eq!(office_com_doc_prop(AppKind::Word), "Document");
        assert_eq!(office_com_doc_prop(AppKind::Excel), "Parent");
        assert_eq!(office_com_doc_prop(AppKind::PowerPoint), "Presentation");
        assert!(is_office_busy_hresult(0x8001_0001_u32 as i32));
        assert!(is_office_busy_hresult(0x8001_010A_u32 as i32));
        assert!(is_office_busy_hresult(0x800A_C472_u32 as i32));
        assert!(!is_office_busy_hresult(0x8004_01E3_u32 as i32));
    }
}
