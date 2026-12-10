//! Cài đặt COM In-Process Server thuần Rust cho `OffTab.Connect`:
//! - `CLSID_OFFTAB_CONNECT`: `{7E4C9A10-3B2F-4D88-9A41-6F8E2C1B4D01}`
//! - `IClassFactory`
//! - `IDTExtensibility2` (`{B65AD801-ABAF-11D0-BB8B-00A0C90F2744}`)

use std::ffi::c_void;
use std::sync::atomic::{AtomicI32, AtomicU32, Ordering};
use std::sync::Mutex;

use offtab_core::app::AppKind;
use windows::core::{Interface, BOOL, GUID, HRESULT};
use windows::Win32::Foundation::{
    CLASS_E_CLASSNOTAVAILABLE, CLASS_E_NOAGGREGATION, E_NOINTERFACE, E_NOTIMPL, E_POINTER, S_FALSE,
    S_OK,
};
use windows::Win32::System::Com::IDispatch;

use crate::office::{detect_current_app, dll_sibling_host_path, query_open_windows};
use crate::pipe_client::AddinClient;

/// CLSID cố định của OffTab COM Add-in (`OffTab.Connect`).
pub const CLSID_OFFTAB_CONNECT: GUID = GUID::from_u128(0x7E4C9A10_3B2F_4D88_9A41_6F8E2C1B4D01);

const IID_IUNKNOWN: GUID = GUID::from_u128(0x00000000_0000_0000_C000_000000000046);
const IID_ICLASSFACTORY: GUID = GUID::from_u128(0x00000001_0000_0000_C000_000000000046);
const IID_IDISPATCH: GUID = GUID::from_u128(0x00020400_0000_0000_C000_000000000046);
pub const IID_IDTEXTENSIBILITY2: GUID = GUID::from_u128(0xB65AD801_ABAF_11D0_BB8B_00A0C90F2744);

static DLL_LOCK_COUNT: AtomicI32 = AtomicI32::new(0);

/// Keeps the DLL loaded while a COM object it implements is alive.
pub(crate) fn dll_lock() {
    DLL_LOCK_COUNT.fetch_add(1, Ordering::SeqCst);
}

pub(crate) fn dll_unlock() {
    DLL_LOCK_COUNT.fetch_sub(1, Ordering::SeqCst);
}

pub fn can_unload_now() -> HRESULT {
    if DLL_LOCK_COUNT.load(Ordering::SeqCst) <= 0 {
        S_OK
    } else {
        S_FALSE
    }
}

/// Xử lý `DllGetClassObject`.
///
/// # Safety
/// Con trỏ `rclsid`, `riid`, `ppv` đến từ COM runtime của Windows.
pub unsafe fn get_class_object(
    rclsid: *const GUID,
    riid: *const GUID,
    ppv: *mut *mut c_void,
) -> HRESULT {
    if ppv.is_null() {
        return E_POINTER;
    }
    *ppv = std::ptr::null_mut();
    if rclsid.is_null() || riid.is_null() {
        return E_POINTER;
    }
    if *rclsid != CLSID_OFFTAB_CONNECT {
        return CLASS_E_CLASSNOTAVAILABLE;
    }

    let factory = OffTabClassFactory::new_raw();
    let hr = factory_query_interface(factory as *mut c_void, riid, ppv);
    factory_release(factory as *mut c_void);
    hr
}

// ---------------------------------------------------------------------------
// IClassFactory
// ---------------------------------------------------------------------------

#[repr(C)]
struct ClassFactoryVtbl {
    query_interface:
        unsafe extern "system" fn(*mut c_void, *const GUID, *mut *mut c_void) -> HRESULT,
    add_ref: unsafe extern "system" fn(*mut c_void) -> u32,
    release: unsafe extern "system" fn(*mut c_void) -> u32,
    create_instance: unsafe extern "system" fn(
        *mut c_void,
        *mut c_void,
        *const GUID,
        *mut *mut c_void,
    ) -> HRESULT,
    lock_server: unsafe extern "system" fn(*mut c_void, BOOL) -> HRESULT,
}

static CLASS_FACTORY_VTBL: ClassFactoryVtbl = ClassFactoryVtbl {
    query_interface: factory_query_interface,
    add_ref: factory_add_ref,
    release: factory_release,
    create_instance: factory_create_instance,
    lock_server: factory_lock_server,
};

#[repr(C)]
struct OffTabClassFactory {
    vtbl: *const ClassFactoryVtbl,
    refs: AtomicU32,
}

impl OffTabClassFactory {
    fn new_raw() -> *mut Self {
        DLL_LOCK_COUNT.fetch_add(1, Ordering::SeqCst);
        Box::into_raw(Box::new(Self {
            vtbl: &CLASS_FACTORY_VTBL,
            refs: AtomicU32::new(1),
        }))
    }
}

unsafe extern "system" fn factory_query_interface(
    this: *mut c_void,
    riid: *const GUID,
    ppv: *mut *mut c_void,
) -> HRESULT {
    if ppv.is_null() {
        return E_POINTER;
    }
    *ppv = std::ptr::null_mut();
    if riid.is_null() {
        return E_POINTER;
    }
    if *riid == IID_IUNKNOWN || *riid == IID_ICLASSFACTORY {
        *ppv = this;
        factory_add_ref(this);
        S_OK
    } else {
        E_NOINTERFACE
    }
}

unsafe extern "system" fn factory_add_ref(this: *mut c_void) -> u32 {
    let obj = &*(this as *const OffTabClassFactory);
    obj.refs.fetch_add(1, Ordering::Relaxed) + 1
}

unsafe extern "system" fn factory_release(this: *mut c_void) -> u32 {
    let obj = &*(this as *const OffTabClassFactory);
    let remaining = obj.refs.fetch_sub(1, Ordering::Release) - 1;
    if remaining == 0 {
        std::sync::atomic::fence(Ordering::Acquire);
        drop(Box::from_raw(this as *mut OffTabClassFactory));
        DLL_LOCK_COUNT.fetch_sub(1, Ordering::SeqCst);
    }
    remaining
}

unsafe extern "system" fn factory_create_instance(
    _this: *mut c_void,
    outer: *mut c_void,
    riid: *const GUID,
    ppv: *mut *mut c_void,
) -> HRESULT {
    if ppv.is_null() {
        return E_POINTER;
    }
    *ppv = std::ptr::null_mut();
    if !outer.is_null() {
        return CLASS_E_NOAGGREGATION;
    }
    if riid.is_null() {
        return E_POINTER;
    }

    let inst = OffTabConnect::new_raw();
    let hr = connect_query_interface(inst as *mut c_void, riid, ppv);
    connect_release(inst as *mut c_void);
    hr
}

unsafe extern "system" fn factory_lock_server(_this: *mut c_void, lock: BOOL) -> HRESULT {
    if lock.as_bool() {
        DLL_LOCK_COUNT.fetch_add(1, Ordering::SeqCst);
    } else {
        DLL_LOCK_COUNT.fetch_sub(1, Ordering::SeqCst);
    }
    S_OK
}

// ---------------------------------------------------------------------------
// IDTExtensibility2 (OffTab.Connect)
// ---------------------------------------------------------------------------

#[repr(C)]
struct Extensibility2Vtbl {
    // IUnknown
    query_interface:
        unsafe extern "system" fn(*mut c_void, *const GUID, *mut *mut c_void) -> HRESULT,
    add_ref: unsafe extern "system" fn(*mut c_void) -> u32,
    release: unsafe extern "system" fn(*mut c_void) -> u32,
    // IDispatch
    get_type_info_count: unsafe extern "system" fn(*mut c_void, *mut u32) -> HRESULT,
    get_type_info: unsafe extern "system" fn(*mut c_void, u32, u32, *mut *mut c_void) -> HRESULT,
    get_ids_of_names: unsafe extern "system" fn(
        *mut c_void,
        *const GUID,
        *const *const u16,
        u32,
        u32,
        *mut i32,
    ) -> HRESULT,
    invoke: unsafe extern "system" fn(
        *mut c_void,
        i32,
        *const GUID,
        u32,
        u16,
        *mut c_void,
        *mut c_void,
        *mut c_void,
        *mut u32,
    ) -> HRESULT,
    // IDTExtensibility2
    on_connection: unsafe extern "system" fn(
        *mut c_void,
        *mut c_void,
        i32,
        *mut c_void,
        *mut *mut c_void,
    ) -> HRESULT,
    on_disconnection: unsafe extern "system" fn(*mut c_void, i32, *mut *mut c_void) -> HRESULT,
    on_add_ins_update: unsafe extern "system" fn(*mut c_void, *mut *mut c_void) -> HRESULT,
    on_startup_complete: unsafe extern "system" fn(*mut c_void, *mut *mut c_void) -> HRESULT,
    on_begin_shutdown: unsafe extern "system" fn(*mut c_void, *mut *mut c_void) -> HRESULT,
}

static EXTENSIBILITY2_VTBL: Extensibility2Vtbl = Extensibility2Vtbl {
    query_interface: connect_query_interface,
    add_ref: connect_add_ref,
    release: connect_release,
    get_type_info_count: connect_get_type_info_count,
    get_type_info: connect_get_type_info,
    get_ids_of_names: connect_get_ids_of_names,
    invoke: connect_invoke,
    on_connection: connect_on_connection,
    on_disconnection: connect_on_disconnection,
    on_add_ins_update: connect_on_add_ins_update,
    on_startup_complete: connect_on_startup_complete,
    on_begin_shutdown: connect_on_begin_shutdown,
};

struct ConnectState {
    app: Option<AppKind>,
    application_raw: usize,
    client: Option<AddinClient>,
    app_events: Option<crate::word_events::Connection>,
}

#[repr(C)]
struct OffTabConnect {
    vtbl: *const Extensibility2Vtbl,
    refs: AtomicU32,
    state: Mutex<ConnectState>,
}

impl OffTabConnect {
    fn new_raw() -> *mut Self {
        DLL_LOCK_COUNT.fetch_add(1, Ordering::SeqCst);
        Box::into_raw(Box::new(Self {
            vtbl: &EXTENSIBILITY2_VTBL,
            refs: AtomicU32::new(1),
            state: Mutex::new(ConnectState {
                app: None,
                application_raw: 0,
                client: None,
                app_events: None,
            }),
        }))
    }

    fn shutdown_and_release_app(&self) {
        let mut guard = match self.state.lock() {
            Ok(g) => g,
            Err(poison) => poison.into_inner(),
        };
        // Before anything else: no keyboard hook may outlive the add-in (or the DLL).
        crate::keys::uninstall();
        if let Some(conn) = guard.app_events.take() {
            // SAFETY: shutdown paths run on Office's UI thread (OnBeginShutdown /
            // OnDisconnection / final Release).
            unsafe { conn.disconnect() };
        }
        if let Some(mut client) = guard.client.take() {
            client.shutdown();
        }
        if guard.application_raw != 0 {
            let raw = guard.application_raw as *mut c_void;
            guard.application_raw = 0;
            unsafe {
                let _owned = IDispatch::from_raw(raw);
            }
        }
    }
}

unsafe extern "system" fn connect_query_interface(
    this: *mut c_void,
    riid: *const GUID,
    ppv: *mut *mut c_void,
) -> HRESULT {
    if ppv.is_null() {
        return E_POINTER;
    }
    *ppv = std::ptr::null_mut();
    if riid.is_null() {
        return E_POINTER;
    }
    if *riid == IID_IUNKNOWN || *riid == IID_IDISPATCH || *riid == IID_IDTEXTENSIBILITY2 {
        *ppv = this;
        connect_add_ref(this);
        S_OK
    } else {
        E_NOINTERFACE
    }
}

unsafe extern "system" fn connect_add_ref(this: *mut c_void) -> u32 {
    let obj = &*(this as *const OffTabConnect);
    obj.refs.fetch_add(1, Ordering::Relaxed) + 1
}

unsafe extern "system" fn connect_release(this: *mut c_void) -> u32 {
    let obj = &*(this as *const OffTabConnect);
    let remaining = obj.refs.fetch_sub(1, Ordering::Release) - 1;
    if remaining == 0 {
        std::sync::atomic::fence(Ordering::Acquire);
        obj.shutdown_and_release_app();
        drop(Box::from_raw(this as *mut OffTabConnect));
        DLL_LOCK_COUNT.fetch_sub(1, Ordering::SeqCst);
    }
    remaining
}

unsafe extern "system" fn connect_get_type_info_count(
    _this: *mut c_void,
    pctinfo: *mut u32,
) -> HRESULT {
    if !pctinfo.is_null() {
        *pctinfo = 0;
    }
    S_OK
}

unsafe extern "system" fn connect_get_type_info(
    _this: *mut c_void,
    _itinfo: u32,
    _lcid: u32,
    pptinfo: *mut *mut c_void,
) -> HRESULT {
    if !pptinfo.is_null() {
        *pptinfo = std::ptr::null_mut();
    }
    E_NOTIMPL
}

unsafe extern "system" fn connect_get_ids_of_names(
    _this: *mut c_void,
    _riid: *const GUID,
    _rgsz_names: *const *const u16,
    _c_names: u32,
    _lcid: u32,
    _rgdispid: *mut i32,
) -> HRESULT {
    E_NOTIMPL
}

unsafe extern "system" fn connect_invoke(
    _this: *mut c_void,
    _dispid: i32,
    _riid: *const GUID,
    _lcid: u32,
    _flags: u16,
    _disp_params: *mut c_void,
    _var_result: *mut c_void,
    _excep_info: *mut c_void,
    _arg_err: *mut u32,
) -> HRESULT {
    E_NOTIMPL
}

unsafe extern "system" fn connect_on_connection(
    this: *mut c_void,
    application: *mut c_void,
    connect_mode: i32,
    _add_in_inst: *mut c_void,
    _custom: *mut *mut c_void,
) -> HRESULT {
    const EXT_CM_STARTUP: i32 = 1;
    let obj = &*(this as *const OffTabConnect);
    let Some(app) = detect_current_app() else {
        return S_OK;
    };
    crate::word_events::trace_connect(app, connect_mode, application.is_null());

    let initial_windows = query_open_windows(application, app);
    let host_exe = dll_sibling_host_path(crate::dll_hmodule());
    let client = AddinClient::start(app, host_exe, initial_windows);
    // Ctrl+Tab between tabs; OnConnection runs on Office's UI thread, which the hook watches.
    if let Some(sender) = client.sender() {
        crate::keys::install(app, sender);
    }

    let mut guard = match obj.state.lock() {
        Ok(g) => g,
        Err(poison) => poison.into_inner(),
    };
    guard.app = Some(app);
    guard.client = Some(client);

    // Application events: strip properties before save (every app) and keep Word's blank
    // tabs from being silently replaced (see `word_events`).
    if !application.is_null() && guard.app_events.is_none() {
        let borrowed = std::mem::ManuallyDrop::new(IDispatch::from_raw(application));
        guard.app_events = crate::word_events::connect(&borrowed, app);
    }

    // Chỉ giữ tham chiếu IDispatch tạm thời khi connect_mode == ext_cm_Startup (1),
    // và giải phóng NGAY trong OnStartupComplete để không chặn Office thoát tiến trình.
    if !application.is_null() && connect_mode == EXT_CM_STARTUP {
        let borrowed = std::mem::ManuallyDrop::new(IDispatch::from_raw(application));
        let cloned: IDispatch = (*borrowed).clone();
        guard.application_raw = cloned.into_raw() as usize;
    }

    S_OK
}

unsafe extern "system" fn connect_on_startup_complete(
    this: *mut c_void,
    _custom: *mut *mut c_void,
) -> HRESULT {
    let obj = &*(this as *const OffTabConnect);
    let mut guard = match obj.state.lock() {
        Ok(g) => g,
        Err(poison) => poison.into_inner(),
    };
    let app_raw = std::mem::take(&mut guard.application_raw);
    if app_raw != 0 {
        if let (Some(app), Some(client)) = (guard.app, guard.client.as_ref()) {
            let windows = query_open_windows(app_raw as *mut c_void, app);
            if !windows.is_empty() {
                client.send_windows(windows);
            }
        }
        // Giải phóng ngay tham chiếu Application để Word/Excel/PowerPoint có thể thoát sạch
        // khi người dùng đóng cửa sổ tài liệu cuối cùng.
        let _owned = IDispatch::from_raw(app_raw as *mut c_void);
    }
    S_OK
}

unsafe extern "system" fn connect_on_add_ins_update(
    _this: *mut c_void,
    _custom: *mut *mut c_void,
) -> HRESULT {
    S_OK
}

unsafe extern "system" fn connect_on_begin_shutdown(
    this: *mut c_void,
    _custom: *mut *mut c_void,
) -> HRESULT {
    let obj = &*(this as *const OffTabConnect);
    obj.shutdown_and_release_app();
    S_OK
}

unsafe extern "system" fn connect_on_disconnection(
    this: *mut c_void,
    _remove_mode: i32,
    _custom: *mut *mut c_void,
) -> HRESULT {
    let obj = &*(this as *const OffTabConnect);
    obj.shutdown_and_release_app();
    S_OK
}

#[cfg(test)]
mod tests {
    use super::*;

    // `DLL_LOCK_COUNT` is process-global; serialize tests that assert `can_unload_now() == S_OK`.
    static LOCK_TEST_GUARD: Mutex<()> = Mutex::new(());

    #[test]
    fn com_class_factory_creates_idtextensibility2_and_tracks_unload_lock() {
        let _guard = LOCK_TEST_GUARD.lock().unwrap();
        unsafe {
            let mut factory_ptr: *mut c_void = std::ptr::null_mut();
            let hr = get_class_object(&CLSID_OFFTAB_CONNECT, &IID_ICLASSFACTORY, &mut factory_ptr);
            assert_eq!(hr, S_OK);
            assert!(!factory_ptr.is_null());
            assert_eq!(can_unload_now(), S_FALSE);

            let factory_vtbl = *(factory_ptr as *const *const ClassFactoryVtbl);
            let mut ext_ptr: *mut c_void = std::ptr::null_mut();
            let hr = ((*factory_vtbl).create_instance)(
                factory_ptr,
                std::ptr::null_mut(),
                &IID_IDTEXTENSIBILITY2,
                &mut ext_ptr,
            );
            assert_eq!(hr, S_OK);
            assert!(!ext_ptr.is_null());

            // Kiểm tra QueryInterface sang IDispatch cũng thành công.
            let ext_vtbl = *(ext_ptr as *const *const Extensibility2Vtbl);
            let mut disp_ptr: *mut c_void = std::ptr::null_mut();
            let hr = ((*ext_vtbl).query_interface)(ext_ptr, &IID_IDISPATCH, &mut disp_ptr);
            assert_eq!(hr, S_OK);
            assert_eq!(disp_ptr, ext_ptr);

            // Giải phóng hết tham chiếu → DllCanUnloadNow trả S_OK.
            ((*ext_vtbl).release)(disp_ptr);
            ((*ext_vtbl).release)(ext_ptr);
            ((*factory_vtbl).release)(factory_ptr);
            assert_eq!(can_unload_now(), S_OK);
        }
    }

    #[test]
    fn unknown_clsid_is_rejected() {
        unsafe {
            let mut out: *mut c_void = std::ptr::null_mut();
            let hr = get_class_object(&GUID::zeroed(), &IID_ICLASSFACTORY, &mut out);
            assert_eq!(hr, CLASS_E_CLASSNOTAVAILABLE);
            assert!(out.is_null());
        }
    }

    #[test]
    fn startup_complete_clears_application_reference_and_after_startup_never_stores_it() {
        let _guard = LOCK_TEST_GUARD.lock().unwrap();
        unsafe {
            let inst = OffTabConnect::new_raw();
            let mut custom: *mut c_void = std::ptr::null_mut();
            // AfterStartup (connect_mode == 0) must not retain application_raw.
            assert_eq!(
                connect_on_connection(
                    inst as *mut c_void,
                    std::ptr::null_mut(),
                    0,
                    std::ptr::null_mut(),
                    &mut custom
                ),
                S_OK
            );
            assert_eq!((*inst).state.lock().unwrap().application_raw, 0);

            // OnStartupComplete with zeroed application_raw returns S_OK cleanly.
            assert_eq!(
                connect_on_startup_complete(inst as *mut c_void, &mut custom),
                S_OK
            );
            assert_eq!((*inst).state.lock().unwrap().application_raw, 0);

            connect_release(inst as *mut c_void);
            assert_eq!(can_unload_now(), S_OK);
        }
    }
}
