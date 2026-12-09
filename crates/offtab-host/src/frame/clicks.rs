//! Clicks and menus on the strip: the right-click menu, clicks that land on a strip behind
//! another window, and which window had the focus before a click.

use super::*;

pub(super) fn cancel_tooltip(hwnd: HWND, inner: &FrameInner) {
    // SAFETY: best-effort kill of one-shot hover timer on live frame window.
    let _ = unsafe { KillTimer(Some(hwnd), TIMER_TOOLTIP) };
    inner.view.borrow_mut().tooltip_tab = None;
    inner.tooltip.borrow_mut().hide();
}

/// Shows the strip's context menu at screen point `pt`: "Tách ra" for the tab at index `tab`
/// when there is one, and "Gộp tất cả cửa sổ vào đây", enabled when the app has other groups.
/// Queues the chosen action.
/// The strip menu's commands and whether each is enabled, for a right-click on tab `tab`
/// (`None`: the empty strip) of a strip with `tab_count` tabs.
pub(super) fn strip_menu_items(
    tab: Option<usize>,
    tab_count: usize,
    can_merge: bool,
) -> Vec<(u32, bool)> {
    let mut items = Vec::new();
    if tab.is_some() {
        // A lone tab already is a group of its own.
        items.push((CMD_DETACH, tab_count > 1));
    }
    items.push((CMD_MERGE_ALL, can_merge));
    items
}

pub(super) fn show_strip_menu(hwnd: HWND, tab: Option<usize>, pt: POINT) {
    let (can_merge, tab_count) = get_inner(hwnd).map_or((false, 0), |inner| {
        let v = inner.view.borrow();
        (v.can_merge, v.titles.len())
    });
    let index = tab.unwrap_or(0);
    // SAFETY: creates a short-lived popup menu and destroys it immediately after.
    let Ok(menu) = (unsafe { CreatePopupMenu() }) else {
        return;
    };
    for (cmd, enabled) in strip_menu_items(tab, tab_count, can_merge) {
        let flags = if enabled {
            MF_STRING
        } else {
            MF_STRING | MF_GRAYED
        };
        // SAFETY: appends to the menu created above.
        unsafe {
            if cmd == CMD_DETACH {
                let _ = AppendMenuW(menu, flags, cmd as usize, w!("Tách ra"));
                let _ = AppendMenuW(menu, MF_SEPARATOR, 0, None);
            } else {
                let _ = AppendMenuW(menu, flags, cmd as usize, w!("Gộp tất cả cửa sổ vào đây"));
            }
        }
    }
    // Required by Win32 so clicking outside the popup menu dismisses it.
    // SAFETY: foreground switch to this thread's own window.
    let _ = unsafe { SetForegroundWindow(hwnd) };
    // SAFETY: modal menu on a live menu and owner window.
    let chosen = unsafe {
        TrackPopupMenu(
            menu,
            TPM_RIGHTBUTTON | TPM_RETURNCMD | TPM_NONOTIFY,
            pt.x,
            pt.y,
            Some(0),
            hwnd,
            None,
        )
    };
    // SAFETY: destroys the menu created above.
    let _ = unsafe { DestroyMenu(menu) };
    // The menu needed the strip in front; hand the keyboard back to the Office document so
    // the strip does not stay its thread's active window.
    let active_doc = get_inner(hwnd).and_then(|i| i.view.borrow().active_doc);
    if let Some(doc) = active_doc {
        // SAFETY: read-only queries plus a foreground switch this thread owns.
        unsafe {
            if GetForegroundWindow() == hwnd && IsWindow(Some(doc)).as_bool() {
                let _ = SetForegroundWindow(doc);
            }
        }
    }
    if let Some(fmsg) = menu_cmd_to_msg(chosen.0 as u32, index) {
        if let Some(inner) = get_inner(hwnd) {
            inner.queue.borrow_mut().push_back(fmsg);
        }
    }
}

pub(crate) fn menu_cmd_to_msg(cmd: u32, index: usize) -> Option<FrameMsg> {
    match cmd {
        CMD_DETACH => Some(FrameMsg::Detach(index)),
        CMD_MERGE_ALL => Some(FrameMsg::MergeAll),
        _ => None,
    }
}

/// Strip clicks whose action does not itself hand the foreground to an Office window (a tab
/// click activates its document, `—`/`□` handle focus themselves). For these, the foreground
/// goes back to the document on button-up, so the keyboard never stays on the strip and a
/// click coming from another app brings this Office group forward.
pub(crate) fn needs_refocus_after_click(hit: Hit) -> bool {
    matches!(
        hit,
        Hit::NewTab | Hit::TabClose(_) | Hit::ScrollLeft | Hit::ScrollRight
    )
}

/// All frames share the host UI thread, so a mouse capture left behind on one frame (its
/// button-up lost) silently routes the NEXT click over ANY frame to it: clicking Excel's "+"
/// then opened a Word document. A button-down never legitimately arrives for a point outside
/// this frame, so when it does, drop the stale capture and hand the click to the frame that
/// is really under the cursor. Returns `true` when the message was not for this frame.
pub(super) fn reroute_stray_click(hwnd: HWND, msg: u32, wparam: WPARAM) -> bool {
    let mut pt = POINT::default();
    // SAFETY: read-only cursor, hit-test and class queries on live handles.
    unsafe {
        if GetCursorPos(&mut pt).is_err() {
            return false;
        }
        let under = WindowFromPoint(pt);
        if under.0.is_null() {
            return false;
        }
        let root = GetAncestor(under, GA_ROOT);
        if root.0.is_null() || root == hwnd {
            return false;
        }
        // Only another frame can receive our click this way; anything else (tooltip, Office)
        // is left to the normal path.
        let mut buf = [0u16; 64];
        let len = GetClassNameW(root, &mut buf) as usize;
        if !String::from_utf16_lossy(&buf[..len]).starts_with("OffTabFrame") {
            return false;
        }
        if GetCapture() == hwnd {
            let _ = ReleaseCapture();
        }
        if ScreenToClient(root, &mut pt).as_bool() {
            let lp = ((pt.y as u16 as isize) << 16) | (pt.x as u16 as isize);
            let _ = SendMessageW(root, msg, Some(wparam), Some(LPARAM(lp)));
        }
    }
    true
}

/// Last foreground window owned by another process (Office, or whatever app the user was in).
pub(super) static LAST_EXTERNAL_FG: AtomicIsize = AtomicIsize::new(0);

pub(super) fn is_own_process(hwnd: HWND) -> bool {
    let mut pid = 0u32;
    // SAFETY: read-only PID lookup on a window handle.
    unsafe { GetWindowThreadProcessId(hwnd, Some(&mut pid)) };
    pid != 0 && pid == std::process::id()
}

/// Records every foreground change (fed from the `EVENT_SYSTEM_FOREGROUND` hook) so a strip
/// click can tell which window the user was really in.
pub fn note_foreground(hwnd: HWND) {
    if !hwnd.0.is_null() && !is_own_process(hwnd) {
        LAST_EXTERNAL_FG.store(hwnd.0 as isize, Ordering::Relaxed);
    }
}

/// The window the user was in when they clicked the strip. Inside a click on a window of a
/// background thread, Windows has already handed the foreground queue to this thread (with
/// no active window yet), so `GetForegroundWindow()` returns NULL there; fall back to the
/// last foreground window seen from another process.
pub(super) fn click_foreground() -> HWND {
    // SAFETY: read-only foreground window query.
    let fg = unsafe { GetForegroundWindow() };
    if fg.0.is_null() || is_own_process(fg) {
        HWND(LAST_EXTERNAL_FG.load(Ordering::Relaxed) as *mut c_void)
    } else {
        fg
    }
}

pub(super) fn same_process(a: HWND, b: HWND) -> bool {
    if a.0.is_null() || b.0.is_null() {
        return false;
    }
    let mut pa = 0u32;
    let mut pb = 0u32;
    // SAFETY: read-only PID lookups on window handles.
    unsafe {
        GetWindowThreadProcessId(a, Some(&mut pa));
        GetWindowThreadProcessId(b, Some(&mut pb));
    }
    pa != 0 && pa == pb
}

pub(crate) fn hit_to_msg(hit: Hit, middle_button: bool) -> Option<FrameMsg> {
    if middle_button {
        return match hit {
            Hit::Tab(i) | Hit::TabClose(i) => Some(FrameMsg::CloseTab(i)),
            _ => None,
        };
    }
    match hit {
        Hit::Tab(i) => Some(FrameMsg::SelectTab(i)),
        Hit::TabClose(i) => Some(FrameMsg::CloseTab(i)),
        Hit::NewTab => Some(FrameMsg::NewTab),
        Hit::Minimize => Some(FrameMsg::Minimize),
        Hit::Maximize => Some(FrameMsg::ToggleMaximize),
        Hit::CloseGroup => Some(FrameMsg::CloseGroup),
        Hit::ScrollLeft | Hit::ScrollRight | Hit::Caption | Hit::Nothing => None,
    }
}
