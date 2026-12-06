use offtab_core::style::{default_restored, needs_restore};
use windows::Win32::System::Com::{
    CoCreateInstance, CoInitializeEx, CLSCTX_ALL, COINIT_APARTMENTTHREADED,
};
use windows::Win32::UI::Shell::{ITaskbarList, TaskbarList};
use windows::Win32::UI::WindowsAndMessaging::{ShowWindow, SW_SHOW};

use crate::win::discover::office_windows;
use crate::win::window::{get_styles, set_styles};

/// Puts caption, frame and taskbar entry back on every Office window that lost them.
/// Windows that already look normal are left untouched. Returns how many were fixed.
pub fn restore_all() -> usize {
    let taskbar = taskbar_list();
    let windows = office_windows();
    // Always report how many were seen, so "restored 0" can be told apart from "saw nothing".
    println!("tìm thấy {} cửa sổ Office", windows.len());
    let mut restored = 0;
    for (hwnd, _kind, title) in windows {
        let current = get_styles(hwnd);
        if !needs_restore(current) {
            continue;
        }
        set_styles(hwnd, default_restored(current));
        if let Some(tb) = &taskbar {
            // SAFETY: COM object created and initialized on this thread.
            let _ = unsafe { tb.AddTab(hwnd) };
        }
        // SAFETY: no pointers; the return value is the previous visibility, not an error.
        let _ = unsafe { ShowWindow(hwnd, SW_SHOW) };
        println!("đã khôi phục: {title}");
        restored += 1;
    }
    restored
}

fn taskbar_list() -> Option<ITaskbarList> {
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
