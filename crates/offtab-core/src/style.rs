// Win32 style bits, declared here so offtab-core never depends on the `windows` crate.
pub const WS_CAPTION: u32 = 0x00C0_0000;
pub const WS_THICKFRAME: u32 = 0x0004_0000;
pub const WS_SYSMENU: u32 = 0x0008_0000;
pub const WS_MINIMIZEBOX: u32 = 0x0002_0000;
pub const WS_MAXIMIZEBOX: u32 = 0x0001_0000;
pub const WS_POPUP: u32 = 0x8000_0000;
pub const WS_CLIPCHILDREN: u32 = 0x0200_0000;

pub const WS_EX_TOOLWINDOW: u32 = 0x0000_0080;
pub const WS_EX_WINDOWEDGE: u32 = 0x0000_0100;
pub const WS_EX_CLIENTEDGE: u32 = 0x0000_0200;
pub const WS_EX_APPWINDOW: u32 = 0x0004_0000;

/// The GWL_STYLE and GWL_EXSTYLE values of a window.
#[derive(Clone, Copy, PartialEq, Eq, Default, Debug, serde::Serialize, serde::Deserialize)]
pub struct WindowStyles {
    pub style: u32,
    pub ex_style: u32,
}

/// Window property OffTab puts on every Office window it manages (set on adoption, removed on
/// release). OffTab no longer changes an Office window's styles, so this, not a missing caption,
/// is how the safety nets (`--restore-all`, orphan recovery, the add-in's crash net and its cloak
/// guard) recognise a managed window.
pub const MANAGED_PROP: &str = "OffTab.Managed";

/// The `MANAGED_PROP` value for a tab of a group of `group_size` tabs; 0 means "remove the
/// mark". The add-in reads it back to tell whether Ctrl+Tab has another tab to go to.
pub fn mark_value(group_size: usize) -> usize {
    group_size
}

/// The group size a `MANAGED_PROP` value stands for (0 when unmarked).
pub fn group_size_from_mark(value: usize) -> usize {
    value
}

const RESTORED_STYLE_ADD: u32 =
    WS_CAPTION | WS_THICKFRAME | WS_SYSMENU | WS_MINIMIZEBOX | WS_MAXIMIZEBOX;
const RESTORED_EX_ADD: u32 = WS_EX_WINDOWEDGE | WS_EX_APPWINDOW;

/// Styles to put back when OffTab releases or crash-recovers a window.
pub fn default_restored(current: WindowStyles) -> WindowStyles {
    WindowStyles {
        style: current.style | RESTORED_STYLE_ADD,
        ex_style: (current.ex_style | RESTORED_EX_ADD) & !WS_EX_TOOLWINDOW,
    }
}

/// True when a window has lost its caption or its resize frame, i.e. it looks like a window an
/// older OffTab (which stripped those bits) left behind. The safety nets still repair such windows.
pub fn needs_restore(s: WindowStyles) -> bool {
    s.style & WS_CAPTION == 0 || s.style & WS_THICKFRAME == 0
}

#[cfg(test)]
mod tests {
    use super::*;

    /// What OffTab versions before the shell mode left on a managed window.
    fn legacy_stripped(w: WindowStyles) -> WindowStyles {
        WindowStyles {
            style: w.style & !(WS_CAPTION | WS_THICKFRAME | WS_MINIMIZEBOX | WS_MAXIMIZEBOX),
            ex_style: w.ex_style & !(WS_EX_APPWINDOW | WS_EX_WINDOWEDGE | WS_EX_CLIENTEDGE),
        }
    }

    #[test]
    fn mark_round_trips_group_size() {
        assert_eq!(group_size_from_mark(mark_value(1)), 1);
        assert_eq!(group_size_from_mark(mark_value(5)), 5);
        // 0 means "remove the mark".
        assert_eq!(mark_value(0), 0);
        // A mark from an older host (any non-null value) still counts as a managed window.
        assert!(group_size_from_mark(1) >= 1);
    }

    fn typical_word_window() -> WindowStyles {
        WindowStyles {
            style: WS_POPUP
                | WS_CAPTION
                | WS_SYSMENU
                | WS_THICKFRAME
                | WS_MINIMIZEBOX
                | WS_MAXIMIZEBOX
                | WS_CLIPCHILDREN,
            ex_style: WS_EX_WINDOWEDGE | WS_EX_APPWINDOW,
        }
    }

    #[test]
    fn default_restored_does_not_invent_a_client_edge() {
        let m = legacy_stripped(typical_word_window());
        let r = default_restored(m);
        assert_ne!(r.ex_style & WS_EX_WINDOWEDGE, 0);
        assert_ne!(r.ex_style & WS_EX_APPWINDOW, 0);
        assert_eq!(r.ex_style & WS_EX_CLIENTEDGE, 0);
    }

    #[test]
    fn default_restored_adds_the_five_bits_back() {
        let m = legacy_stripped(typical_word_window());
        let r = default_restored(m);
        for bit in [
            WS_CAPTION,
            WS_THICKFRAME,
            WS_SYSMENU,
            WS_MINIMIZEBOX,
            WS_MAXIMIZEBOX,
        ] {
            assert_ne!(r.style & bit, 0);
        }
    }

    #[test]
    fn needs_restore_detects_a_stripped_window() {
        let normal = typical_word_window();
        let stripped = legacy_stripped(normal);
        assert!(!needs_restore(normal));
        assert!(needs_restore(stripped));
    }

    #[test]
    fn needs_restore_is_true_when_only_the_caption_is_missing() {
        let w = typical_word_window();
        let s = WindowStyles {
            style: w.style & !WS_CAPTION,
            ..w
        };
        assert!(needs_restore(s));
    }

    #[test]
    fn needs_restore_is_true_when_only_the_thick_frame_is_missing() {
        let w = typical_word_window();
        let s = WindowStyles {
            style: w.style & !WS_THICKFRAME,
            ..w
        };
        assert!(needs_restore(s));
    }
}
