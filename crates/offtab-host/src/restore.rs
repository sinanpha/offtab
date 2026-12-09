use std::cell::RefCell;

use offtab_core::app::AppKind;
use offtab_core::filter;
use offtab_core::state::PersistedState;
use offtab_core::style::{default_restored, needs_restore};
use windows::Win32::Foundation::HWND;
use windows::Win32::System::Com::{
    CoCreateInstance, CoInitializeEx, CLSCTX_ALL, COINIT_APARTMENTTHREADED,
};
use windows::Win32::UI::Shell::{ITaskbarList, TaskbarList};
use windows::Win32::UI::WindowsAndMessaging::{ShowWindow, SW_SHOW};

use crate::win::discover::office_windows;
use crate::win::window::{
    get_styles, has_managed_mark, is_visible, is_window, set_managed_mark, set_rect, set_styles,
    window_class, window_text,
};

/// Asks every other running OffTab host to give its windows back and exit, and waits up to
/// 5 s for each. Without this `--restore-all` would restore the windows only for the running
/// host to take them back at its next sync, and the uninstaller could not delete the exe.
/// A host quits its message loop on `WM_QUIT` and then releases everything it managed.
pub fn stop_running_hosts() -> usize {
    use windows::Win32::Foundation::{CloseHandle, LPARAM, WAIT_OBJECT_0, WPARAM};
    use windows::Win32::System::Threading::{
        GetCurrentProcessId, OpenProcess, WaitForSingleObject, PROCESS_SYNCHRONIZE,
    };
    use windows::Win32::UI::WindowsAndMessaging::{
        EnumWindows, GetWindowThreadProcessId, PostThreadMessageW, WM_QUIT,
    };

    unsafe extern "system" fn collect(hwnd: HWND, lparam: LPARAM) -> windows::core::BOOL {
        // SAFETY: lparam is the `&mut Vec` passed below, alive for the synchronous enumeration.
        let found = unsafe { &mut *(lparam.0 as *mut Vec<(String, u32, u32)>) };
        if let Some(class) = window_class(hwnd) {
            let mut pid = 0u32;
            // SAFETY: read-only owner lookup on an enumerated window.
            let tid = unsafe { GetWindowThreadProcessId(hwnd, Some(&mut pid)) };
            found.push((class, pid, tid));
        }
        windows::core::BOOL(1)
    }

    let mut windows: Vec<(String, u32, u32)> = Vec::new();
    // SAFETY: `windows` outlives the synchronous enumeration; the callback is its only user.
    let _ = unsafe { EnumWindows(Some(collect), LPARAM(&mut windows as *mut _ as isize)) };
    // SAFETY: always returns this process's id.
    let own = unsafe { GetCurrentProcessId() };
    let mut stopped = 0;
    for (pid, tid) in host_ui_threads(&windows, own) {
        // SAFETY: SYNCHRONIZE-only handle, closed below.
        let process = unsafe { OpenProcess(PROCESS_SYNCHRONIZE, false, pid) }.ok();
        // SAFETY: plain thread message; the host's GetMessageW loop ends on WM_QUIT.
        if unsafe { PostThreadMessageW(tid, WM_QUIT, WPARAM(0), LPARAM(0)) }.is_err() {
            eprintln!("không gửi được yêu cầu thoát tới host OffTab (pid {pid})");
        } else if let Some(h) = process {
            // SAFETY: waits on the handle opened above.
            if unsafe { WaitForSingleObject(h, 5000) } == WAIT_OBJECT_0 {
                println!("host OffTab đang chạy (pid {pid}) đã trả cửa sổ và thoát");
                stopped += 1;
            } else {
                eprintln!("host OffTab (pid {pid}) chưa thoát sau 5 giây");
            }
        }
        if let Some(h) = process {
            // SAFETY: handle opened above, closed once.
            let _ = unsafe { CloseHandle(h) };
        }
    }
    stopped
}

/// `(pid, ui thread)` of every other process that owns OffTab tab strips, without repeats.
pub(crate) fn host_ui_threads(windows: &[(String, u32, u32)], own_pid: u32) -> Vec<(u32, u32)> {
    let mut out: Vec<(u32, u32)> = Vec::new();
    for (class, pid, tid) in windows {
        if *pid != own_pid && class.starts_with("OffTabFrame") && !out.contains(&(*pid, *tid)) {
            out.push((*pid, *tid));
        }
    }
    out
}

/// Result of a `--restore-all` run. Skipping a healthy window is neither.
pub struct Outcome {
    pub restored: usize,
    /// Windows still stripped after the attempt, plus 1 if enumeration itself failed.
    pub failed: usize,
}

/// Gives back every Office window OffTab managed: uncloaks it, clears the managed mark, puts
/// its taskbar entry back and shows it, and repairs the caption / frame an older OffTab
/// stripped. Windows that were never managed are left untouched. Style repairs are verified by
/// reading the styles back, never by trusting a return value (UIPI silently blocks writes to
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
    for (hwnd, kind, title) in windows {
        // A tab cloaked by a still-running add-in must become visible again too.
        crate::cloak::uncloak_if_cloaked(hwnd);
        let marked = has_managed_mark(hwnd);
        let current = get_styles(hwnd);
        let stripped = needs_restore(current);
        if !marked && !stripped {
            continue;
        }
        set_managed_mark(hwnd, 0);
        if stripped {
            set_styles(hwnd, default_restored(current));
            if needs_restore(get_styles(hwnd)) {
                eprintln!("không khôi phục được: {title}");
                out.failed += 1;
                continue;
            }
        }
        give_back(hwnd, kind, &title);
        println!("đã khôi phục: {title}");
        out.restored += 1;
    }
    clear_taskbar_cache();
    out
}

/// Restores windows recorded as orphans by a previous host run that exited abnormally.
///
/// Only touches a window when all three hold (Ruling R22): `IsWindow`, its class is an
/// Office frame class, and it carries OffTab's managed mark or the caption / frame an older
/// OffTab stripped (protecting healthy windows if Windows recycled the HWND). Every orphan
/// entry is cleared from `state.orphans` regardless.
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
        let Some(kind) = window_class(hwnd)
            .as_deref()
            .and_then(AppKind::from_window_class)
        else {
            continue;
        };
        crate::cloak::uncloak_if_cloaked(hwnd);
        let marked = has_managed_mark(hwnd);
        let stripped = needs_restore(get_styles(hwnd));
        if !marked && !stripped {
            continue;
        }
        set_managed_mark(hwnd, 0);

        if stripped {
            set_styles(hwnd, orphan.original);
            if needs_restore(get_styles(hwnd)) {
                eprintln!("không khôi phục được orphan HWND 0x{:X}", orphan.hwnd);
                out.failed += 1;
                continue;
            }
        }

        set_rect(hwnd, orphan.original_rect);
        give_back(hwnd, kind, &window_text(hwnd));
        out.restored += 1;
    }

    out
}

/// Puts a recovered window back on the taskbar and on screen. A hidden window is only shown
/// when it holds a document: Word parks closed documents' windows hidden in an internal pool,
/// and showing one of those leaves a visible zombie window that keeps Word from exiting.
fn give_back(hwnd: HWND, kind: AppKind, title: &str) {
    let holds_document = filter::extract_document_name(title, kind).is_some_and(|n| !n.is_empty());
    if !is_visible(hwnd) && !holds_document {
        return;
    }
    taskbar_set_tab(hwnd, true);
    // SAFETY: no pointers; the return value is the previous visibility, not an error.
    let _ = unsafe { ShowWindow(hwnd, SW_SHOW) };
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

#[cfg(test)]
mod tests {
    use super::*;

    fn w(class: &str, pid: u32, tid: u32) -> (String, u32, u32) {
        (class.to_string(), pid, tid)
    }

    /// `--restore-all` must first stop a running host, or the host takes the windows back at
    /// its next sync. Its UI thread is the one that owns the tab strips.
    #[test]
    fn the_running_hosts_ui_thread_is_found_by_its_tab_strips() {
        let windows = [
            w("OffTabFrameWord", 40, 7),
            w("OffTabFrameExcel", 40, 7),
            w("OpusApp", 90, 3),
            w("OffTabPreviewCard", 40, 7),
            w("OffTabFramePpt", 41, 9),
            // This very process (a `--demo` strip, say) is never asked to quit.
            w("OffTabFrameWord", 12, 2),
        ];
        assert_eq!(host_ui_threads(&windows, 12), vec![(40, 7), (41, 9)]);
        assert!(host_ui_threads(&[w("OpusApp", 90, 3)], 12).is_empty());
    }
}
