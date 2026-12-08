use std::cell::RefCell;

use offtab_core::app::AppKind;
use offtab_core::state::PersistedState;
use offtab_core::style::{default_restored, needs_restore};
use windows::Win32::Foundation::HWND;
use windows::Win32::System::Com::{
    CoCreateInstance, CoInitializeEx, CLSCTX_ALL, COINIT_APARTMENTTHREADED,
};
use windows::Win32::UI::Shell::{ITaskbarList, TaskbarList};
use windows::Win32::UI::WindowsAndMessaging::{ShowWindow, SW_SHOW};

use crate::win::discover::office_windows;
use crate::win::window::{get_styles, is_window, set_rect, set_styles, window_class};

/// Result of a `--restore-all` run. Skipping a healthy window is neither.
pub struct Outcome {
    pub restored: usize,
    /// Windows still stripped after the attempt, plus 1 if enumeration itself failed.
    pub failed: usize,
}

/// Puts caption, frame and taskbar entry back on every Office window that lost them.
/// Windows that already look normal are left untouched. Success is verified by reading
/// the styles back, never by trusting a return value (UIPI silently blocks writes to
/// elevated windows).
pub fn restore_all() -> Outcome {
    let windows = match office_windows() {
        Ok(w) => w,
        Err(e) => {
            eprintln!("không liệt kê được cửa sổ ({e})");
            return Outcome {
                restored: 0,
                failed: 1,
            };
        }
    };
    // Always report how many were seen, so "restored 0" can be told apart from "saw nothing".
    println!("tìm thấy {} cửa sổ Office", windows.len());
    let mut out = Outcome {
        restored: 0,
        failed: 0,
    };
    for (hwnd, _kind, title) in windows {
        // A tab cloaked by a still-running add-in must become visible again too.
        crate::cloak::uncloak_if_cloaked(hwnd);
        let current = get_styles(hwnd);
        if !needs_restore(current) {
            continue;
        }
        set_styles(hwnd, default_restored(current));
        if needs_restore(get_styles(hwnd)) {
            eprintln!("không khôi phục được: {title}");
            out.failed += 1;
            continue;
        }
        taskbar_set_tab(hwnd, true);
        // SAFETY: no pointers; the return value is the previous visibility, not an error.
        let _ = unsafe { ShowWindow(hwnd, SW_SHOW) };
        println!("đã khôi phục: {title}");
        out.restored += 1;
    }
    clear_taskbar_cache();
    out
}

/// Restores windows recorded as orphans by a previous host run that exited abnormally.
///
/// Only touches a window when all three hold (Ruling R22): `IsWindow`, its class is an
/// Office frame class, and `needs_restore` is true (protecting healthy windows if Windows
/// recycled the HWND). Every orphan entry is cleared from `state.orphans` regardless.
pub fn restore_orphans(state: &mut PersistedState) -> Outcome {
    if state.orphans.is_empty() {
        return Outcome {
            restored: 0,
            failed: 0,
        };
    }

    let mut out = Outcome {
        restored: 0,
        failed: 0,
    };

    for orphan in state.orphans.drain(..) {
        let hwnd = HWND(orphan.hwnd as *mut core::ffi::c_void);
        if !is_window(hwnd) {
            continue;
        }
        let is_office = window_class(hwnd)
            .as_deref()
            .and_then(AppKind::from_window_class)
            .is_some();
        if !is_office {
            continue;
        }
        crate::cloak::uncloak_if_cloaked(hwnd);
        if !needs_restore(get_styles(hwnd)) {
            continue;
        }

        set_styles(hwnd, orphan.original);
        if needs_restore(get_styles(hwnd)) {
            eprintln!("không khôi phục được orphan HWND 0x{:X}", orphan.hwnd);
            out.failed += 1;
            continue;
        }

        set_rect(hwnd, orphan.original_rect);
        taskbar_set_tab(hwnd, true);
        // SAFETY: no pointers; return value is previous visibility, not an error.
        let _ = unsafe { ShowWindow(hwnd, SW_SHOW) };
        out.restored += 1;
    }

    out
}

thread_local! {
    /// Cached UI-thread `ITaskbarList` proxy so tab switches do not pay `CoCreateInstance`
    /// + `HrInit` RPC overhead on every call. Cleared deterministically via `clear_taskbar_cache`.
    static TASKBAR_CACHE: RefCell<Option<ITaskbarList>> = const { RefCell::new(None) };
}

fn create_taskbar_list() -> Option<ITaskbarList> {
    // SAFETY: called once on this thread before any other COM use. S_FALSE/mode mismatch is fine.
    let _ = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) };
    // SAFETY: COM is initialized above; the CLSID/interface pair is valid.
    let tb: ITaskbarList = match unsafe { CoCreateInstance(&TaskbarList, None, CLSCTX_ALL) } {
        Ok(tb) => tb,
        Err(e) => {
            eprintln!("không tạo được ITaskbarList ({e}); bỏ qua khôi phục mục taskbar");
            return None;
        }
    };
    // SAFETY: HrInit must precede AddTab/DeleteTab; the object is live.
    if let Err(e) = unsafe { tb.HrInit() } {
        eprintln!("ITaskbarList::HrInit lỗi ({e}); bỏ qua khôi phục mục taskbar");
        return None;
    }
    Some(tb)
}

/// Calls `ITaskbarList::AddTab` or `DeleteTab` using the UI thread's cached COM proxy.
/// If the call fails (e.g. `explorer.exe` restarted), recreates the proxy once and retries.
pub(crate) fn taskbar_set_tab(hwnd: HWND, visible: bool) {
    let apply = |tb: &ITaskbarList| -> windows::core::Result<()> {
        // SAFETY: `tb` was created and initialized with `HrInit` on this thread.
        unsafe {
            if visible {
                tb.AddTab(hwnd)
            } else {
                tb.DeleteTab(hwnd)
            }
        }
    };

    TASKBAR_CACHE.with(|slot| {
        let mut cache = slot.borrow_mut();
        if cache.is_none() {
            *cache = create_taskbar_list();
        }
        let failed = match cache.as_ref() {
            Some(tb) => apply(tb).is_err(),
            None => return,
        };
        if failed {
            *cache = create_taskbar_list();
            if let Some(tb) = cache.as_ref() {
                let _ = apply(tb);
            }
        }
    });
}

/// Deterministically releases the cached `ITaskbarList` COM proxy before host exit.
pub(crate) fn clear_taskbar_cache() {
    TASKBAR_CACHE.with(|slot| {
        if let Ok(mut cache) = slot.try_borrow_mut() {
            *cache = None;
        }
    });
}
