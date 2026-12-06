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
    let taskbar = taskbar_list();
    let mut out = Outcome {
        restored: 0,
        failed: 0,
    };
    for (hwnd, _kind, title) in windows {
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
        if let Some(tb) = &taskbar {
            // SAFETY: COM object created and initialized on this thread.
            let _ = unsafe { tb.AddTab(hwnd) };
        }
        // SAFETY: no pointers; the return value is the previous visibility, not an error.
        let _ = unsafe { ShowWindow(hwnd, SW_SHOW) };
        println!("đã khôi phục: {title}");
        out.restored += 1;
    }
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

    let mut taskbar: Option<Option<ITaskbarList>> = None;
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
        if !is_office || !needs_restore(get_styles(hwnd)) {
            continue;
        }

        set_styles(hwnd, orphan.original);
        if needs_restore(get_styles(hwnd)) {
            eprintln!("không khôi phục được orphan HWND 0x{:X}", orphan.hwnd);
            out.failed += 1;
            continue;
        }

        set_rect(hwnd, orphan.original_rect);
        if let Some(tb) = taskbar.get_or_insert_with(taskbar_list).as_ref() {
            // SAFETY: COM object created and initialized on this thread.
            let _ = unsafe { tb.AddTab(hwnd) };
        }
        // SAFETY: no pointers; return value is previous visibility, not an error.
        let _ = unsafe { ShowWindow(hwnd, SW_SHOW) };
        out.restored += 1;
    }

    out
}

pub(crate) fn taskbar_list() -> Option<ITaskbarList> {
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
