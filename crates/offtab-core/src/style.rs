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

/// Only the Windows caption goes. Office draws its own minimize / maximize buttons from
/// `WS_MINIMIZEBOX` / `WS_MAXIMIZEBOX`, and `WS_THICKFRAME` is what lets Windows resize, Snap
/// (Win+Arrow, Snap layouts, dragging to a screen edge) and maximize the window natively; the
/// host maps each of those onto the whole tab group.
const MANAGED_STYLE_STRIP: u32 = WS_CAPTION;
const MANAGED_EX_STRIP: u32 = WS_EX_APPWINDOW | WS_EX_WINDOWEDGE | WS_EX_CLIENTEDGE;
const RESTORED_STYLE_ADD: u32 =
    WS_CAPTION | WS_THICKFRAME | WS_SYSMENU | WS_MINIMIZEBOX | WS_MAXIMIZEBOX;
const RESTORED_EX_ADD: u32 = WS_EX_WINDOWEDGE | WS_EX_APPWINDOW;

/// Styles for a window OffTab manages: strips the Windows caption only. WS_POPUP, WS_SYSMENU,
/// the resize frame and the minimize / maximize boxes are always kept (see the tests).
pub fn managed(original: WindowStyles) -> WindowStyles {
    WindowStyles {
        style: original.style & !MANAGED_STYLE_STRIP,
        ex_style: original.ex_style & !MANAGED_EX_STRIP,
    }
}

/// Controls whether a managed Office window represents its app group on Windows Taskbar,
/// Alt+Tab, and third-party docks (e.g. `windock`). Active tabs set `WS_EX_APPWINDOW` and
/// clear `WS_EX_TOOLWINDOW`; inactive tabs clear `WS_EX_APPWINDOW` and set `WS_EX_TOOLWINDOW`
/// so warm visible background tabs never create duplicate dock/taskbar previews.
pub fn with_taskbar_entry(styles: WindowStyles, on_taskbar: bool) -> WindowStyles {
    let ex_style = if on_taskbar {
        (styles.ex_style | WS_EX_APPWINDOW) & !WS_EX_TOOLWINDOW
    } else {
        (styles.ex_style & !WS_EX_APPWINDOW) | WS_EX_TOOLWINDOW
    };
    WindowStyles {
        style: styles.style,
        ex_style,
    }
}

/// Styles to put back when OffTab releases or crash-recovers a window.
pub fn default_restored(current: WindowStyles) -> WindowStyles {
    WindowStyles {
        style: current.style | RESTORED_STYLE_ADD,
        ex_style: (current.ex_style | RESTORED_EX_ADD) & !WS_EX_TOOLWINDOW,
    }
}

/// True when a window has lost its caption or its resize frame, i.e. it looks
/// like a window OffTab stripped. `--restore-all` only touches such windows.
pub fn needs_restore(s: WindowStyles) -> bool {
    s.style & WS_CAPTION == 0 || s.style & WS_THICKFRAME == 0
}

#[cfg(test)]
mod tests {
    use super::*;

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
    fn managed_strips_only_the_caption() {
        let m = managed(typical_word_window());
        assert_eq!(m.style & WS_CAPTION, 0);
        assert_eq!(m.style, typical_word_window().style & !WS_CAPTION);
    }

    #[test]
    fn managed_keeps_the_resize_frame() {
        // Windows only resizes, Snaps (Win+Arrow, Snap layouts, screen edges) and maximizes
        // windows that have it; the host maps all of that onto the whole tab group.
        let m = managed(typical_word_window());
        assert_ne!(m.style & WS_THICKFRAME, 0);
    }

    #[test]
    fn managed_keeps_office_minimize_and_maximize_buttons() {
        // Office draws its own title-bar buttons from these bits: without them its
        // minimize / maximize buttons disappear and only the close button is left.
        let m = managed(typical_word_window());
        assert_ne!(m.style & WS_MINIMIZEBOX, 0);
        assert_ne!(m.style & WS_MAXIMIZEBOX, 0);
    }

    #[test]
    fn managed_keeps_popup_and_sysmenu() {
        // Spike do duoc: bo WS_POPUP hoac WS_SYSMENU la mo duong toi SetParent,
        // thu da giet huong A. Hai bit nay bat kha xam pham.
        let m = managed(typical_word_window());
        assert_ne!(m.style & WS_POPUP, 0);
        assert_ne!(m.style & WS_SYSMENU, 0);
    }

    #[test]
    fn managed_keeps_unrelated_bits() {
        let m = managed(typical_word_window());
        assert_ne!(m.style & WS_CLIPCHILDREN, 0);
    }

    #[test]
    fn managed_strips_the_three_ex_bits() {
        let m = managed(typical_word_window());
        assert_eq!(m.ex_style & WS_EX_APPWINDOW, 0);
        assert_eq!(m.ex_style & WS_EX_WINDOWEDGE, 0);
        assert_eq!(m.ex_style & WS_EX_CLIENTEDGE, 0);
    }

    #[test]
    fn managed_strips_a_client_edge_when_the_window_has_one() {
        let with_edge = WindowStyles {
            ex_style: typical_word_window().ex_style | WS_EX_CLIENTEDGE,
            ..typical_word_window()
        };
        assert_ne!(with_edge.ex_style & WS_EX_CLIENTEDGE, 0); // fixture really has the bit
        let m = managed(with_edge);
        assert_eq!(m.ex_style & WS_EX_CLIENTEDGE, 0);
    }

    #[test]
    fn default_restored_does_not_invent_a_client_edge() {
        let m = managed(typical_word_window());
        let r = default_restored(m);
        assert_ne!(r.ex_style & WS_EX_WINDOWEDGE, 0);
        assert_ne!(r.ex_style & WS_EX_APPWINDOW, 0);
        assert_eq!(r.ex_style & WS_EX_CLIENTEDGE, 0);
    }

    #[test]
    fn managed_is_idempotent() {
        let once = managed(typical_word_window());
        assert_eq!(managed(once), once);
    }

    #[test]
    fn default_restored_adds_the_five_bits_back() {
        let m = managed(typical_word_window());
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
        let stripped = managed(normal);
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

    #[test]
    fn with_taskbar_entry_toggles_appwindow_and_toolwindow_bits() {
        let m = managed(typical_word_window());
        assert_eq!(m.ex_style & WS_EX_APPWINDOW, 0);
        let on = with_taskbar_entry(m, true);
        assert_ne!(on.ex_style & WS_EX_APPWINDOW, 0);
        assert_eq!(on.ex_style & WS_EX_TOOLWINDOW, 0);
        assert_eq!(on.style, m.style);

        let off = with_taskbar_entry(on, false);
        assert_eq!(off.ex_style & WS_EX_APPWINDOW, 0);
        assert_ne!(off.ex_style & WS_EX_TOOLWINDOW, 0);
        assert_eq!(off.style, m.style);

        // Switching back on removes WS_EX_TOOLWINDOW cleanly
        let back_on = with_taskbar_entry(off, true);
        assert_eq!(back_on, on);

        // Crash recovery (`default_restored`) always strips WS_EX_TOOLWINDOW
        let recovered = default_restored(off);
        assert_eq!(recovered.ex_style & WS_EX_TOOLWINDOW, 0);
        assert_ne!(recovered.ex_style & WS_EX_APPWINDOW, 0);
    }
}
