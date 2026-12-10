use std::cell::{Cell, RefCell};
use std::collections::{HashMap, HashSet};
use std::sync::mpsc::Sender;

use windows::Win32::Foundation::{HWND, LPARAM, WPARAM};
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::Accessibility::{SetWinEventHook, UnhookWinEvent, HWINEVENTHOOK};
use windows::Win32::UI::WindowsAndMessaging::{
    GetClassNameW, PostThreadMessageW, EVENT_OBJECT_DESTROY, EVENT_OBJECT_HIDE,
    EVENT_OBJECT_LOCATIONCHANGE, EVENT_OBJECT_NAMECHANGE, EVENT_OBJECT_SHOW,
    EVENT_SYSTEM_FOREGROUND, EVENT_SYSTEM_MINIMIZEEND, EVENT_SYSTEM_MINIMIZESTART,
    EVENT_SYSTEM_MOVESIZEEND, OBJID_WINDOW, WINEVENT_OUTOFCONTEXT, WINEVENT_SKIPOWNPROCESS, WM_APP,
};

/// Posted to the host UI thread whenever a WinEvent is queued so `GetMessageW` returns
/// immediately instead of staying asleep after running the out-of-context callback.
pub const WM_APP_WATCH_WAKE: u32 = WM_APP + 1;

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum WatchEvent {
    Appeared(HWND),
    Hidden(HWND),
    Destroyed(HWND),
    Foreground(HWND),
    Minimized(HWND),
    Restored(HWND),
    Moved(HWND),
    MoveSizeEnd(HWND),
}

struct HookSink {
    tx: Sender<WatchEvent>,
    thread_id: u32,
    wake_posted: Cell<bool>,
    tracked: HashSet<isize>,
    /// Location/name-change hooks, one per Office process (see `set_watched_processes`).
    per_process: HashMap<u32, HWINEVENTHOOK>,
}

thread_local! {
    static WATCH_SINK: RefCell<Option<HookSink>> = const { RefCell::new(None) };
}

/// Owns the active `SetWinEventHook` registrations and unhooks them on drop.
pub struct WatchHandle {
    hooks: Vec<HWINEVENTHOOK>,
}

impl Drop for WatchHandle {
    fn drop(&mut self) {
        for h in self.hooks.drain(..) {
            if !h.is_invalid() {
                // SAFETY: `h` was returned by `SetWinEventHook` on this thread.
                let _ = unsafe { UnhookWinEvent(h) };
            }
        }
        WATCH_SINK.with(|cell| {
            if let Ok(mut slot) = cell.try_borrow_mut() {
                if let Some(sink) = slot.as_mut() {
                    for (_, h) in sink.per_process.drain() {
                        // SAFETY: `h` was returned by `SetWinEventHook` on this thread.
                        let _ = unsafe { UnhookWinEvent(h) };
                    }
                }
                *slot = None;
            }
        });
    }
}

/// Installs out-of-context WinEvent hooks on the current UI thread.
pub fn install(tx: Sender<WatchEvent>) -> windows::core::Result<WatchHandle> {
    // SAFETY: always returns the calling thread's ID.
    let thread_id = unsafe { GetCurrentThreadId() };
    WATCH_SINK.with(|cell| {
        *cell.borrow_mut() = Some(HookSink {
            tx,
            thread_id,
            wake_posted: Cell::new(false),
            tracked: HashSet::new(),
            per_process: HashMap::new(),
        });
    });

    // Narrow hook ranges keep callback overhead near zero. Foreground omits
    // WINEVENT_SKIPOWNPROCESS so we also observe our own Frame becoming foreground.
    // Location and name changes are NOT hooked system-wide: Windows raises them for every
    // cursor and caret move in every app (~130/s while the mouse moves, measured), and each
    // delivery costs the host ~30-80 µs even when filtered out at once. They are hooked per
    // Office process instead (`set_watched_processes`).
    let specs: [(u32, u32, u32); 4] = [
        (
            EVENT_SYSTEM_FOREGROUND,
            EVENT_SYSTEM_FOREGROUND,
            WINEVENT_OUTOFCONTEXT,
        ),
        (
            EVENT_SYSTEM_MOVESIZEEND,
            EVENT_SYSTEM_MOVESIZEEND,
            WINEVENT_OUTOFCONTEXT | WINEVENT_SKIPOWNPROCESS,
        ),
        (
            EVENT_SYSTEM_MINIMIZESTART,
            EVENT_SYSTEM_MINIMIZEEND,
            WINEVENT_OUTOFCONTEXT | WINEVENT_SKIPOWNPROCESS,
        ),
        (
            EVENT_OBJECT_DESTROY,
            EVENT_OBJECT_HIDE,
            WINEVENT_OUTOFCONTEXT | WINEVENT_SKIPOWNPROCESS,
        ),
    ];

    let mut hooks = Vec::with_capacity(specs.len());
    for (min_ev, max_ev, flags) in specs {
        // SAFETY: out-of-context hook runs `win_event_proc` on this thread's message loop.
        let h = unsafe { SetWinEventHook(min_ev, max_ev, None, Some(win_event_proc), 0, 0, flags) };
        if h.is_invalid() {
            let err = windows::core::Error::from_thread();
            drop(WatchHandle { hooks });
            return Err(err);
        }
        hooks.push(h);
    }

    Ok(WatchHandle { hooks })
}

/// Updates the fast-path set of Office HWNDs currently tracked by `App`.
/// High-frequency global events (`EVENT_OBJECT_LOCATIONCHANGE`, etc.) for non-tracked
/// windows are dropped directly inside `win_event_proc` without waking the UI loop.
pub fn set_tracked_hwnds(hwnds: impl IntoIterator<Item = isize>) {
    WATCH_SINK.with(|cell| {
        if let Ok(mut slot) = cell.try_borrow_mut() {
            if let Some(sink) = slot.as_mut() {
                sink.tracked.clear();
                sink.tracked.extend(hwnds);
            }
        }
    });
}

/// Which processes to hook and unhook to go from `current` to `wanted`, sorted. Pid 0 is
/// never hooked: to `SetWinEventHook` it means every process.
pub(crate) fn hook_plan(current: &HashSet<u32>, wanted: &HashSet<u32>) -> (Vec<u32>, Vec<u32>) {
    let mut add: Vec<u32> = wanted
        .iter()
        .copied()
        .filter(|&p| p != 0 && !current.contains(&p))
        .collect();
    let mut remove: Vec<u32> = current
        .iter()
        .copied()
        .filter(|p| !wanted.contains(p))
        .collect();
    add.sort_unstable();
    remove.sort_unstable();
    (add, remove)
}

/// Hooks location and name changes (window moved, title changed) for exactly these
/// processes: the Office processes that own a tracked window or have an add-in connected.
/// New Office windows are still found system-wide through show/foreground events.
pub fn set_watched_processes(pids: impl IntoIterator<Item = u32>) {
    let wanted: HashSet<u32> = pids.into_iter().collect();
    WATCH_SINK.with(|cell| {
        let Ok(mut slot) = cell.try_borrow_mut() else {
            return;
        };
        let Some(sink) = slot.as_mut() else {
            return;
        };
        let current: HashSet<u32> = sink.per_process.keys().copied().collect();
        let (add, remove) = hook_plan(&current, &wanted);
        for pid in remove {
            if let Some(h) = sink.per_process.remove(&pid) {
                // SAFETY: `h` was returned by `SetWinEventHook` on this thread.
                let _ = unsafe { UnhookWinEvent(h) };
            }
        }
        for pid in add {
            // SAFETY: out-of-context hook for one process, run on this thread's message loop.
            let h = unsafe {
                SetWinEventHook(
                    EVENT_OBJECT_LOCATIONCHANGE,
                    EVENT_OBJECT_NAMECHANGE,
                    None,
                    Some(win_event_proc),
                    pid,
                    0,
                    WINEVENT_OUTOFCONTEXT,
                )
            };
            if !h.is_invalid() {
                sink.per_process.insert(pid, h);
            }
        }
    });
}

fn eq_ascii_utf16(wide: &[u16], ascii: &str) -> bool {
    wide.len() == ascii.len() && wide.iter().zip(ascii.bytes()).all(|(&w, b)| w == b as u16)
}

pub(crate) fn is_office_or_slideshow_class_w(wide: &[u16]) -> bool {
    eq_ascii_utf16(wide, "OpusApp")
        || eq_ascii_utf16(wide, "XLMAIN")
        || eq_ascii_utf16(wide, "PPTFrameClass")
        || eq_ascii_utf16(wide, "screenClass")
}

fn is_office_or_slideshow_class(hwnd: HWND) -> bool {
    let mut buf = [0u16; 64];
    // SAFETY: stack buffer of 64 UTF-16 code units; read-only class query.
    let len = unsafe { GetClassNameW(hwnd, &mut buf) };
    if len <= 0 {
        return false;
    }
    is_office_or_slideshow_class_w(&buf[..len as usize])
}

/// Clears the coalesced wake flag right before draining the `WatchEvent` channel.
pub fn clear_wake_flag() {
    WATCH_SINK.with(|cell| {
        if let Ok(slot) = cell.try_borrow() {
            if let Some(sink) = slot.as_ref() {
                sink.wake_posted.set(false);
            }
        }
    });
}

pub(crate) fn should_accept_object(hwnd: HWND, id_object: i32, id_child: i32) -> bool {
    !hwnd.0.is_null() && id_object == OBJID_WINDOW.0 && id_child == 0
}

pub(crate) fn classify_event(event: u32, hwnd: HWND) -> Option<WatchEvent> {
    match event {
        EVENT_OBJECT_SHOW | EVENT_OBJECT_NAMECHANGE => Some(WatchEvent::Appeared(hwnd)),
        EVENT_OBJECT_HIDE => Some(WatchEvent::Hidden(hwnd)),
        EVENT_OBJECT_DESTROY => Some(WatchEvent::Destroyed(hwnd)),
        EVENT_SYSTEM_FOREGROUND => Some(WatchEvent::Foreground(hwnd)),
        EVENT_SYSTEM_MINIMIZESTART => Some(WatchEvent::Minimized(hwnd)),
        EVENT_SYSTEM_MINIMIZEEND => Some(WatchEvent::Restored(hwnd)),
        EVENT_OBJECT_LOCATIONCHANGE => Some(WatchEvent::Moved(hwnd)),
        EVENT_SYSTEM_MOVESIZEEND => Some(WatchEvent::MoveSizeEnd(hwnd)),
        _ => None,
    }
}

// Must not panic: unwinding out of an `extern "system"` callback aborts the process.
unsafe extern "system" fn win_event_proc(
    _hook: HWINEVENTHOOK,
    event: u32,
    hwnd: HWND,
    id_object: i32,
    id_child: i32,
    _event_thread: u32,
    _event_time: u32,
) {
    if !should_accept_object(hwnd, id_object, id_child) {
        return;
    }
    let Some(ev) = classify_event(event, hwnd) else {
        return;
    };
    WATCH_SINK.with(|cell| {
        if let Ok(slot) = cell.try_borrow() {
            if let Some(sink) = slot.as_ref() {
                let raw = hwnd.0 as isize;
                let accept = match event {
                    EVENT_SYSTEM_FOREGROUND => true,
                    EVENT_OBJECT_LOCATIONCHANGE
                    | EVENT_OBJECT_HIDE
                    | EVENT_OBJECT_DESTROY
                    | EVENT_SYSTEM_MINIMIZESTART
                    | EVENT_SYSTEM_MINIMIZEEND
                    | EVENT_SYSTEM_MOVESIZEEND => sink.tracked.contains(&raw),
                    EVENT_OBJECT_SHOW | EVENT_OBJECT_NAMECHANGE => {
                        sink.tracked.contains(&raw) || is_office_or_slideshow_class(hwnd)
                    }
                    _ => false,
                };
                if !accept {
                    return;
                }
                let _ = sink.tx.send(ev);
                if !sink.wake_posted.replace(true) {
                    // SAFETY: thread_id is our live UI thread; wakes GetMessageW immediately.
                    let _ = unsafe {
                        PostThreadMessageW(sink.thread_id, WM_APP_WATCH_WAKE, WPARAM(0), LPARAM(0))
                    };
                }
            }
        }
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn per_process_hooks_follow_the_wanted_processes() {
        let current: HashSet<u32> = [10, 20].into();
        let wanted: HashSet<u32> = [20, 30, 40].into();
        let (add, remove) = hook_plan(&current, &wanted);
        assert_eq!(add, vec![30, 40]);
        assert_eq!(remove, vec![10]);
        assert_eq!(hook_plan(&wanted, &wanted), (vec![], vec![]));
    }

    #[test]
    fn pid_zero_is_never_hooked_because_it_means_every_process() {
        let wanted: HashSet<u32> = [0, 7].into();
        let (add, _) = hook_plan(&HashSet::new(), &wanted);
        assert_eq!(add, vec![7]);
    }
    use std::ffi::c_void;
    use windows::Win32::UI::WindowsAndMessaging::{EVENT_OBJECT_CREATE, OBJID_CARET};

    fn fake_hwnd() -> HWND {
        HWND(0x1234 as *mut c_void)
    }

    #[test]
    fn should_accept_object_filters_non_window_and_child_events() {
        let h = fake_hwnd();
        assert!(should_accept_object(h, OBJID_WINDOW.0, 0));
        assert!(!should_accept_object(h, OBJID_CARET.0, 0));
        assert!(!should_accept_object(h, OBJID_WINDOW.0, 1));
        assert!(!should_accept_object(
            HWND(std::ptr::null_mut()),
            OBJID_WINDOW.0,
            0
        ));
    }

    #[test]
    fn classify_event_maps_all_watched_events_and_ignores_others() {
        let h = fake_hwnd();
        assert_eq!(
            classify_event(EVENT_OBJECT_SHOW, h),
            Some(WatchEvent::Appeared(h))
        );
        assert_eq!(
            classify_event(EVENT_OBJECT_NAMECHANGE, h),
            Some(WatchEvent::Appeared(h))
        );
        assert_eq!(
            classify_event(EVENT_OBJECT_HIDE, h),
            Some(WatchEvent::Hidden(h))
        );
        assert_eq!(
            classify_event(EVENT_OBJECT_DESTROY, h),
            Some(WatchEvent::Destroyed(h))
        );
        assert_eq!(
            classify_event(EVENT_SYSTEM_FOREGROUND, h),
            Some(WatchEvent::Foreground(h))
        );
        assert_eq!(
            classify_event(EVENT_SYSTEM_MINIMIZESTART, h),
            Some(WatchEvent::Minimized(h))
        );
        assert_eq!(
            classify_event(EVENT_SYSTEM_MINIMIZEEND, h),
            Some(WatchEvent::Restored(h))
        );
        assert_eq!(
            classify_event(EVENT_OBJECT_LOCATIONCHANGE, h),
            Some(WatchEvent::Moved(h))
        );
        assert_eq!(
            classify_event(EVENT_SYSTEM_MOVESIZEEND, h),
            Some(WatchEvent::MoveSizeEnd(h))
        );
        assert_eq!(classify_event(EVENT_OBJECT_CREATE, h), None);
    }

    #[test]
    fn utf16_office_class_matcher_handles_targets_and_rejects_others() {
        let to_w = |s: &str| -> Vec<u16> { s.encode_utf16().collect() };
        assert!(is_office_or_slideshow_class_w(&to_w("OpusApp")));
        assert!(is_office_or_slideshow_class_w(&to_w("XLMAIN")));
        assert!(is_office_or_slideshow_class_w(&to_w("PPTFrameClass")));
        assert!(is_office_or_slideshow_class_w(&to_w("screenClass")));
        assert!(!is_office_or_slideshow_class_w(&to_w("opusapp")));
        assert!(!is_office_or_slideshow_class_w(&to_w("Chrome_WidgetWin_1")));
        assert!(!is_office_or_slideshow_class_w(&[]));
    }
}
