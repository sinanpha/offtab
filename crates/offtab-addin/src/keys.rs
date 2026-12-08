//! Ctrl+Tab / Ctrl+Shift+Tab switch OffTab tabs, like Chrome.
//!
//! A thread keyboard hook on Office's UI thread (the thread that connects the add-in) sees
//! each key before Office does. When the focus is in a document window OffTab has tabbed
//! (it carries the managed mark) and the group has another tab, the key is swallowed and the
//! host is asked to switch tabs. Everything else reaches Office untouched: detached windows
//! (Excel keeps its own Ctrl+Tab window switching there), dialogs, a lone tab, Ctrl+Alt+Tab,
//! and Word's Ctrl+Tab inside a table, which inserts a tab character.

use std::ffi::c_void;
use std::sync::atomic::{AtomicBool, AtomicIsize, Ordering};
use std::sync::Mutex;

use offtab_core::app::AppKind;
use offtab_core::ipc::ClientMsg;
use windows::core::{Interface, BOOL};
use windows::Win32::Foundation::{HINSTANCE, HWND, LPARAM, LRESULT, WPARAM};
use windows::Win32::System::Com::IDispatch;
use windows::Win32::System::Threading::{GetCurrentProcessId, GetCurrentThreadId};
use windows::Win32::UI::Accessibility::AccessibleObjectFromWindow;
use windows::Win32::UI::Input::KeyboardAndMouse::{
    GetActiveWindow, GetFocus, GetKeyState, VIRTUAL_KEY, VK_CONTROL, VK_LWIN, VK_MENU, VK_RWIN,
    VK_SHIFT, VK_TAB,
};
use windows::Win32::UI::WindowsAndMessaging::{
    CallNextHookEx, EnumWindows, GetAncestor, GetClassNameW, GetWindowThreadProcessId,
    IsWindowVisible, SetWindowsHookExW, UnhookWindowsHookEx, GA_ROOT, HC_ACTION, HHOOK,
    OBJID_NATIVEOM, WH_KEYBOARD,
};

use crate::office::{get_bool_prop_with_arg, get_dispatch_prop, has_managed_mark};
use crate::pipe_client::ClientSender;

/// Word's document pane, the window that has the focus while typing.
const WORD_DOC_PANE_CLASS: &str = "_WwG";
/// `WdInformation.wdWithInTable`.
const WD_WITH_IN_TABLE: i32 = 12;

static HOOK: AtomicIsize = AtomicIsize::new(0);
static TARGET: Mutex<Option<(AppKind, ClientSender)>> = Mutex::new(None);
/// The last Tab key-down was swallowed, so its key-up is too.
static SWALLOWED_DOWN: AtomicBool = AtomicBool::new(false);

/// Installs the hook on the calling thread, which must be Office's UI thread.
pub(crate) fn install(app: AppKind, sender: ClientSender) {
    if let Ok(mut g) = TARGET.lock() {
        *g = Some((app, sender));
    }
    if HOOK.load(Ordering::SeqCst) != 0 {
        return;
    }
    let hmod = HINSTANCE(crate::dll_hmodule() as *mut c_void);
    // SAFETY: thread hook on this (UI) thread; `keyboard_proc` lives in this DLL, which stays
    // loaded until `uninstall` runs on shutdown.
    let hook = unsafe {
        SetWindowsHookExW(
            WH_KEYBOARD,
            Some(keyboard_proc),
            Some(hmod),
            GetCurrentThreadId(),
        )
    };
    if let Ok(h) = hook {
        HOOK.store(h.0 as isize, Ordering::SeqCst);
    }
}

/// Removes the hook (before the add-in disconnects and the DLL may be unloaded).
pub(crate) fn uninstall() {
    let h = HOOK.swap(0, Ordering::SeqCst);
    if h != 0 {
        // SAFETY: a hook handle this module installed.
        let _ = unsafe { UnhookWindowsHookEx(HHOOK(h as *mut c_void)) };
    }
    if let Ok(mut g) = TARGET.lock() {
        *g = None;
    }
    SWALLOWED_DOWN.store(false, Ordering::SeqCst);
}

unsafe extern "system" fn keyboard_proc(code: i32, wparam: WPARAM, lparam: LPARAM) -> LRESULT {
    if code == HC_ACTION as i32 && wparam.0 == usize::from(VK_TAB.0) {
        let key_up = (lparam.0 as u32) & 0x8000_0000 != 0;
        if key_up {
            if SWALLOWED_DOWN.swap(false, Ordering::SeqCst) {
                return LRESULT(1);
            }
        } else if let Some((sender, msg)) = cycle_request() {
            if sender.send(msg) {
                SWALLOWED_DOWN.store(true, Ordering::SeqCst);
                return LRESULT(1);
            }
        } else {
            SWALLOWED_DOWN.store(false, Ordering::SeqCst);
        }
    }
    CallNextHookEx(None, code, wparam, lparam)
}

fn is_down(vk: VIRTUAL_KEY) -> bool {
    // SAFETY: reads this thread's keyboard state.
    unsafe { GetKeyState(i32::from(vk.0)) < 0 }
}

/// What to send for the Tab key-down being processed, or `None` to leave it to Office.
fn cycle_request() -> Option<(ClientSender, ClientMsg)> {
    if !is_down(VK_CONTROL) || is_down(VK_MENU) || is_down(VK_LWIN) || is_down(VK_RWIN) {
        return None;
    }
    let (app, sender) = TARGET.lock().ok()?.clone()?;
    // SAFETY: focus queries for this thread.
    let focus = unsafe {
        let f = GetFocus();
        if f.0.is_null() {
            GetActiveWindow()
        } else {
            f
        }
    };
    if focus.0.is_null() {
        return None;
    }
    // SAFETY: read-only query on a live window of this thread.
    let root = unsafe { GetAncestor(focus, GA_ROOT) };
    if class_name(root) != app.window_class() || !has_managed_mark(root) {
        return None;
    }
    if tabbed_window_count(app) < 2 {
        return None;
    }
    if app == AppKind::Word
        && class_name(focus) == WORD_DOC_PANE_CLASS
        && word_selection_in_table(focus)
    {
        return None;
    }
    Some((
        sender,
        ClientMsg::CycleTab {
            hwnd: root.0 as isize,
            forward: !is_down(VK_SHIFT),
        },
    ))
}

fn class_name(hwnd: HWND) -> String {
    let mut buf = [0u16; 64];
    // SAFETY: bounded read into a local buffer.
    let len = unsafe { GetClassNameW(hwnd, &mut buf) } as usize;
    String::from_utf16_lossy(&buf[..len.min(buf.len())])
}

/// Visible, OffTab-marked document windows of this process (attached tabs).
fn tabbed_window_count(app: AppKind) -> usize {
    struct Ctx {
        class: &'static str,
        pid: u32,
        count: usize,
    }
    unsafe extern "system" fn enum_proc(hwnd: HWND, lparam: LPARAM) -> BOOL {
        let ctx = &mut *(lparam.0 as *mut Ctx);
        let mut pid = 0u32;
        GetWindowThreadProcessId(hwnd, Some(&mut pid));
        if pid == ctx.pid
            && IsWindowVisible(hwnd).as_bool()
            && class_name(hwnd) == ctx.class
            && has_managed_mark(hwnd)
        {
            ctx.count += 1;
        }
        BOOL(1)
    }
    let mut ctx = Ctx {
        class: app.window_class(),
        // SAFETY: trivial query.
        pid: unsafe { GetCurrentProcessId() },
        count: 0,
    };
    // SAFETY: the callback only touches `ctx`, which outlives this synchronous call.
    unsafe {
        let _ = EnumWindows(Some(enum_proc), LPARAM(&mut ctx as *mut Ctx as isize));
    }
    ctx.count
}

/// `true` when Word's selection in the document pane `pane` is inside a table.
fn word_selection_in_table(pane: HWND) -> bool {
    let mut raw: *mut c_void = std::ptr::null_mut();
    // SAFETY: in-process object model of our own Office window; on success `raw` is an
    // AddRef'd `Window` IDispatch that `from_raw` takes ownership of.
    unsafe {
        if AccessibleObjectFromWindow(pane, OBJID_NATIVEOM.0 as u32, &IDispatch::IID, &mut raw)
            .is_err()
            || raw.is_null()
        {
            return false;
        }
        let window = IDispatch::from_raw(raw);
        let Some(selection) = get_dispatch_prop(&window, "Selection") else {
            return false;
        };
        get_bool_prop_with_arg(&selection, "Information", WD_WITH_IN_TABLE).unwrap_or(false)
    }
}
