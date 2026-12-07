use offtab_core::layout::{self, Hit, NcZone, Rect, STRIP_HEIGHT_DIP};
use windows::Win32::Foundation::{HWND, LRESULT, POINT};
use windows::Win32::UI::WindowsAndMessaging::{
    IsZoomed, HTBOTTOM, HTBOTTOMLEFT, HTBOTTOMRIGHT, HTCAPTION, HTCLIENT, HTCLOSE, HTLEFT,
    HTMAXBUTTON, HTMINBUTTON, HTRIGHT, HTTOP, HTTOPLEFT, HTTOPRIGHT,
};

use crate::frame::client_rect_screen;
use crate::win::window::get_rect;

/// Maps a screen-space cursor point on `frame` to a Win32 `WM_NCHITTEST` hit code.
///
/// All geometry math stays in `offtab_core::layout` (`nc_hit` and `hit_test`); this
/// module only maps `NcZone` / `Hit` to Win32 `HT*` constants.
pub fn hit_test_nc(frame: HWND, pt: POINT, dpi: u32, tab_count: usize, scroll_x: i32) -> LRESULT {
    let Some(bounds) = client_rect_screen(frame).or_else(|| get_rect(frame)) else {
        return LRESULT(HTCLIENT as isize);
    };
    // SAFETY: read-only maximized state query on live handle.
    let maximized = unsafe { IsZoomed(frame).as_bool() };
    LRESULT(classify_nc_scrolled(bounds, pt.x, pt.y, tab_count, dpi, maximized, scroll_x) as isize)
}

#[cfg_attr(not(test), allow(dead_code))]
pub(crate) fn classify_nc(
    frame: Rect,
    x: i32,
    y: i32,
    tab_count: usize,
    dpi: u32,
    maximized: bool,
) -> u32 {
    classify_nc_scrolled(frame, x, y, tab_count, dpi, maximized, 0)
}

pub(crate) fn classify_nc_scrolled(
    frame: Rect,
    x: i32,
    y: i32,
    tab_count: usize,
    dpi: u32,
    maximized: bool,
    scroll_x: i32,
) -> u32 {
    if maximized {
        return if y < frame.top + layout::scale(STRIP_HEIGHT_DIP, dpi) {
            strip_hit_to_nc(frame, x, y, tab_count, dpi, scroll_x)
        } else {
            HTCLIENT
        };
    }

    match layout::nc_hit(frame, x, y, dpi) {
        NcZone::TopLeft => HTTOPLEFT,
        NcZone::TopRight => HTTOPRIGHT,
        NcZone::BottomLeft => HTBOTTOMLEFT,
        NcZone::BottomRight => HTBOTTOMRIGHT,
        NcZone::Left => HTLEFT,
        NcZone::Right => HTRIGHT,
        NcZone::Top => HTTOP,
        NcZone::Bottom => HTBOTTOM,
        NcZone::Caption => strip_hit_to_nc(frame, x, y, tab_count, dpi, scroll_x),
        NcZone::Client => HTCLIENT,
    }
}

fn strip_hit_to_nc(frame: Rect, x: i32, y: i32, tab_count: usize, dpi: u32, scroll_x: i32) -> u32 {
    let local_x = x - frame.left;
    let local_y = y - frame.top;
    match layout::hit_test_scrolled(frame.width(), tab_count, dpi, scroll_x, local_x, local_y) {
        Hit::Minimize => HTMINBUTTON,
        Hit::Maximize => HTMAXBUTTON,
        Hit::CloseGroup => HTCLOSE,
        Hit::Tab(_) | Hit::TabClose(_) | Hit::NewTab | Hit::ScrollLeft | Hit::ScrollRight => {
            HTCLIENT
        }
        Hit::Caption | Hit::Nothing => HTCAPTION,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sample_frame() -> Rect {
        Rect {
            left: 100,
            top: 50,
            right: 1100,
            bottom: 650,
        }
    }

    #[test]
    fn maps_all_resize_edges_and_corners_when_normal() {
        let f = sample_frame();
        assert_eq!(
            classify_nc(f, f.left + 2, f.top + 2, 2, 96, false),
            HTTOPLEFT
        );
        assert_eq!(
            classify_nc(f, f.right - 2, f.top + 2, 2, 96, false),
            HTTOPRIGHT
        );
        assert_eq!(
            classify_nc(f, f.left + 2, f.bottom - 2, 2, 96, false),
            HTBOTTOMLEFT
        );
        assert_eq!(
            classify_nc(f, f.right - 2, f.bottom - 2, 2, 96, false),
            HTBOTTOMRIGHT
        );
        assert_eq!(
            classify_nc(f, f.left + 2, f.top + 300, 2, 96, false),
            HTLEFT
        );
        assert_eq!(
            classify_nc(f, f.right - 2, f.top + 300, 2, 96, false),
            HTRIGHT
        );
        assert_eq!(classify_nc(f, f.left + 500, f.top + 2, 2, 96, false), HTTOP);
        assert_eq!(
            classify_nc(f, f.left + 500, f.bottom - 2, 2, 96, false),
            HTBOTTOM
        );
    }

    #[test]
    fn maps_strip_window_buttons_tabs_and_caption() {
        let f = sample_frame();
        let y = f.top + 17;
        // Three window buttons (46px each from right edge)
        assert_eq!(classify_nc(f, f.right - 20, y, 2, 96, false), HTCLOSE);
        assert_eq!(classify_nc(f, f.right - 66, y, 2, 96, false), HTMAXBUTTON);
        assert_eq!(classify_nc(f, f.right - 112, y, 2, 96, false), HTMINBUTTON);
        // Tab body, tab close, and `+` stay HTCLIENT so clicks go to WM_LBUTTONDOWN
        assert_eq!(classify_nc(f, f.left + 40, y, 2, 96, false), HTCLIENT);
        assert_eq!(classify_nc(f, f.left + 230, y, 2, 96, false), HTCLIENT);
        assert_eq!(classify_nc(f, f.left + 490, y, 2, 96, false), HTCLIENT);
        // Empty strip space is HTCAPTION for drag / double-click / Aero Snap
        assert_eq!(classify_nc(f, f.left + 650, y, 2, 96, false), HTCAPTION);
        // Below strip is HTCLIENT
        assert_eq!(
            classify_nc(f, f.left + 500, f.top + 200, 2, 96, false),
            HTCLIENT
        );
    }

    #[test]
    fn maximized_disables_resize_edges_so_corners_hit_close_and_tabs() {
        let f = Rect {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1040,
        };
        // Fitts's law: top-right corner hits Close, not resize corner
        assert_eq!(classify_nc(f, 1919, 0, 2, 96, true), HTCLOSE);
        // Top-left pixel on tab 0 hits client tab, not top resize edge
        assert_eq!(classify_nc(f, 10, 0, 2, 96, true), HTCLIENT);
        // Left edge below strip is client, not left resize edge
        assert_eq!(classify_nc(f, 0, 300, 2, 96, true), HTCLIENT);
        // Empty strip at top pixel is caption (drag down to unmaximize)
        assert_eq!(classify_nc(f, 1000, 0, 2, 96, true), HTCAPTION);
    }

    #[test]
    fn resize_edge_scales_with_dpi() {
        let f = sample_frame();
        // At 192 DPI resize edge is 16px, so +12px from left is HTLEFT; at 96 DPI it's HTCLIENT.
        assert_eq!(
            classify_nc(f, f.left + 12, f.top + 300, 2, 192, false),
            HTLEFT
        );
        assert_eq!(
            classify_nc(f, f.left + 12, f.top + 300, 2, 96, false),
            HTCLIENT
        );
    }

    #[test]
    fn overflow_scroll_buttons_map_to_client_when_maximized() {
        let f = Rect {
            left: 0,
            top: 0,
            right: 1000,
            bottom: 600,
        };
        // 20 tabs overflow at 1000px: `<` is at [0, 28), `>` is at [788, 816), `+` at [816, 862)
        assert_eq!(classify_nc_scrolled(f, 10, 17, 20, 96, true, 0), HTCLIENT);
        assert_eq!(classify_nc_scrolled(f, 800, 17, 20, 96, true, 0), HTCLIENT);
        assert_eq!(classify_nc_scrolled(f, 830, 17, 20, 96, true, 0), HTCLIENT);
        assert_eq!(
            classify_nc_scrolled(f, 880, 17, 20, 96, true, 0),
            HTMINBUTTON
        );
    }
}
