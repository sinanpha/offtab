//! OffTab COM Add-in DLL (`offtab_addin.dll`).
//!
//! Được Microsoft Word, Excel và PowerPoint nạp tự động theo khoá HKCU
//! `Software\Microsoft\Office\{Word,Excel,PowerPoint}\Addins\OffTab.Connect`
//! (`LoadBehavior = 3`), tự bật `offtab.exe --from-addin` khi Office mở và
//! tự khôi phục style cửa sổ Office nếu host gặp sự cố.

mod com;
mod keys;
mod office;
mod pipe_client;
mod sink;
mod strip;
mod word_events;

use std::ffi::c_void;
use std::sync::atomic::{AtomicUsize, Ordering};

use windows::core::{BOOL, GUID, HRESULT};
use windows::Win32::Foundation::HINSTANCE;
use windows::Win32::System::SystemServices::DLL_PROCESS_ATTACH;

pub use com::CLSID_OFFTAB_CONNECT;

static DLL_HMODULE: AtomicUsize = AtomicUsize::new(0);

pub(crate) fn dll_hmodule() -> usize {
    DLL_HMODULE.load(Ordering::Relaxed)
}

/// Điểm vào DLL: lưu `HINSTANCE` để tìm `offtab.exe` nằm cùng thư mục.
///
/// # Safety
/// Do trình nạp DLL của Windows gọi.
#[no_mangle]
pub unsafe extern "system" fn DllMain(
    hinst_dll: HINSTANCE,
    fdw_reason: u32,
    _lpv_reserved: *mut c_void,
) -> BOOL {
    if fdw_reason == DLL_PROCESS_ATTACH {
        DLL_HMODULE.store(hinst_dll.0 as usize, Ordering::Relaxed);
    }
    BOOL(1)
}

/// Điểm vào COM In-Process Server: trả về `IClassFactory` cho `OffTab.Connect`.
///
/// # Safety
/// Do COM runtime của Windows gọi.
#[no_mangle]
pub unsafe extern "system" fn DllGetClassObject(
    rclsid: *const GUID,
    riid: *const GUID,
    ppv: *mut *mut c_void,
) -> HRESULT {
    com::get_class_object(rclsid, riid, ppv)
}

/// Cho COM biết liệu DLL đã có thể giải phóng khỏi bộ nhớ hay chưa.
///
/// # Safety
/// Do COM runtime của Windows gọi.
#[no_mangle]
pub unsafe extern "system" fn DllCanUnloadNow() -> HRESULT {
    com::can_unload_now()
}
