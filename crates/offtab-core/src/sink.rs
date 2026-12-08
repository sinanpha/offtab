//! Shared contract for the in-process "cloak sink" that the COM add-in runs inside each Office
//! process.
//!
//! DWM only accepts `DWMWA_CLOAK` from the process that owns the window (a cross-process call
//! returns `E_ACCESSDENIED`), so the host asks the add-in to cloak or uncloak an Office window
//! by sending [`WM_OFFTAB_CLOAK`] to a message-only window of class [`SINK_CLASS`] whose title
//! is [`sink_window_title`] of the Office process id.
//!
//! Message contract: `wParam` = 1 to cloak, 0 to uncloak; `lParam` = the target `HWND`.
//! The sink answers [`SINK_OK`] when DWM accepted the change.
//!
//! [`WM_OFFTAB_HOST`] (`wParam` = host process id) tells the sink which host process to watch,
//! so its "uncloak everything when the host exits" safety net also covers a host that was
//! started after the add-in's pipe session ended (the add-in never reconnects).

/// Window class of the add-in's message-only sink window.
pub const SINK_CLASS: &str = "OffTab.AddinSink";

/// `WM_APP + 0x4F1`: cloak/uncloak request. Private to [`SINK_CLASS`] windows.
pub const WM_OFFTAB_CLOAK: u32 = 0x8000 + 0x4F1;

/// `WM_APP + 0x4F2`: "I am the host now", `wParam` = host process id. Older add-ins ignore it.
pub const WM_OFFTAB_HOST: u32 = 0x8000 + 0x4F2;

/// Reply value meaning DWM accepted the cloak change.
pub const SINK_OK: isize = 1;

/// Title of the sink window for the Office process `pid`, so the host can find it with
/// `FindWindowExW(HWND_MESSAGE, ..)` from the target window's process id.
pub fn sink_window_title(pid: u32) -> String {
    format!("OffTab.AddinSink.{pid}")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sink_title_embeds_pid_and_is_unique_per_process() {
        assert_eq!(sink_window_title(4242), "OffTab.AddinSink.4242");
        assert_ne!(sink_window_title(1), sink_window_title(11));
    }

    #[test]
    fn cloak_message_lives_in_wm_app_range() {
        assert!((0x8000..0xC000).contains(&WM_OFFTAB_CLOAK));
        assert!((0x8000..0xC000).contains(&WM_OFFTAB_HOST));
        assert_ne!(WM_OFFTAB_CLOAK, WM_OFFTAB_HOST);
    }
}
