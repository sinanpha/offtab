//! Lightweight pure-Win32 GDI hover tooltip popup that follows OffTab's exact Dark/Light
//! theme, never steals focus (`WS_EX_NOACTIVATE | WS_EX_TRANSPARENT`), and adds zero extra DLLs.

use std::cell::RefCell;
use std::ffi::c_void;
use std::rc::Rc;
use std::sync::Once;

use offtab_core::layout;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{COLORREF, HWND, LPARAM, LRESULT, POINT, RECT, WPARAM};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, CreateFontIndirectW, CreatePen, CreateSolidBrush, DeleteObject, DrawTextW,
    EndPaint, GetDC, GetMonitorInfoW, InvalidateRect, MonitorFromPoint, Rectangle, ReleaseDC,
    SelectObject, SetBkMode, SetTextColor, CLEARTYPE_QUALITY, DT_CALCRECT, DT_END_ELLIPSIS,
    DT_LEFT, DT_NOPREFIX, DT_WORDBREAK, FW_NORMAL, HBRUSH, HFONT, LOGFONTW, MONITORINFO,
    MONITOR_DEFAULTTONEAREST, PAINTSTRUCT, PS_SOLID, TRANSPARENT,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, GetWindowLongPtrW, IsWindow, IsWindowVisible,
    RegisterClassExW, SetWindowLongPtrW, SetWindowPos, ShowWindow, CREATESTRUCTW, CS_DROPSHADOW,
    GWLP_USERDATA, HWND_TOPMOST, SWP_NOACTIVATE, SWP_SHOWWINDOW, SW_HIDE, WM_ERASEBKGND,
    WM_NCCREATE, WM_NCDESTROY, WM_PAINT, WNDCLASSEXW, WS_EX_NOACTIVATE, WS_EX_TOOLWINDOW,
    WS_EX_TOPMOST, WS_EX_TRANSPARENT, WS_POPUP,
};

use crate::render::ThemeMode;

const TOOLTIP_CLASS: PCWSTR = w!("OffTabTooltip");
const MAX_WIDTH_DIP: i32 = 520;
const PAD_X_DIP: i32 = 9;
const PAD_Y_DIP: i32 = 5;

struct TooltipState {
    text_wide: Vec<u16>,
    dpi: u32,
    theme: ThemeMode,
}

/// Manages one lazily-created themed Win32 tooltip popup for a `Frame`.
pub struct TooltipPopup {
    hwnd: Option<HWND>,
    state: Rc<RefCell<TooltipState>>,
}

impl TooltipPopup {
    pub fn new() -> Self {
        Self {
            hwnd: None,
            state: Rc::new(RefCell::new(TooltipState {
                text_wide: Vec::new(),
                dpi: 96,
                theme: ThemeMode::DarkGray,
            })),
        }
    }

    /// Shows the tooltip below `(anchor_x, anchor_y)` (screen coordinates), clamped cleanly
    /// inside the nearest monitor's work area.
    pub fn show(&mut self, text: &str, anchor_x: i32, anchor_y: i32, dpi: u32, theme: ThemeMode) {
        let trimmed = text.trim();
        if trimmed.is_empty() {
            self.hide();
            return;
        }
        let dpi = dpi.max(96);
        let Some(hwnd) = self.ensure_window() else {
            return;
        };

        let mut wide: Vec<u16> = trimmed.encode_utf16().collect();
        let pad_x = layout::scale(PAD_X_DIP, dpi);
        let pad_y = layout::scale(PAD_Y_DIP, dpi);
        let max_text_w = layout::scale(MAX_WIDTH_DIP, dpi);

        let (text_w, text_h) = measure_text(&mut wide, dpi, max_text_w);
        let win_w = (text_w + 2 * pad_x).min(max_text_w + 2 * pad_x).max(24);
        let win_h = (text_h + 2 * pad_y).max(20);

        {
            let mut s = self.state.borrow_mut();
            s.text_wide = wide;
            s.dpi = dpi;
            s.theme = theme;
        }

        let (x, y) = clamp_to_monitor_work(anchor_x - win_w / 2, anchor_y, win_w, win_h);
        // SAFETY: live tooltip HWND; SWP_NOACTIVATE + WS_EX_NOACTIVATE never steals focus.
        unsafe {
            let _ = SetWindowPos(
                hwnd,
                Some(HWND_TOPMOST),
                x,
                y,
                win_w,
                win_h,
                SWP_NOACTIVATE | SWP_SHOWWINDOW,
            );
            let _ = InvalidateRect(Some(hwnd), None, false);
        }
    }

    pub fn hide(&mut self) {
        if let Some(hwnd) = self.hwnd {
            // SAFETY: read-only visibility check + hide on owned popup handle.
            unsafe {
                if IsWindow(Some(hwnd)).as_bool() && IsWindowVisible(hwnd).as_bool() {
                    let _ = ShowWindow(hwnd, SW_HIDE);
                }
            }
        }
    }

    pub fn destroy(&mut self) {
        if let Some(hwnd) = self.hwnd.take() {
            // SAFETY: destroying owned popup handle; WM_NCDESTROY reclaims its Rc clone.
            unsafe {
                if IsWindow(Some(hwnd)).as_bool() {
                    let _ = DestroyWindow(hwnd);
                }
            }
        }
    }

    fn ensure_window(&mut self) -> Option<HWND> {
        if let Some(hwnd) = self.hwnd {
            if unsafe { IsWindow(Some(hwnd)).as_bool() } {
                return Some(hwnd);
            }
            self.hwnd = None;
        }
        register_class().ok()?;
        let hinstance = unsafe { GetModuleHandleW(None).ok()? };
        let raw = Rc::into_raw(Rc::clone(&self.state));
        let hwnd = unsafe {
            CreateWindowExW(
                WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TOPMOST | WS_EX_TRANSPARENT,
                TOOLTIP_CLASS,
                PCWSTR::null(),
                WS_POPUP,
                0,
                0,
                1,
                1,
                None,
                None,
                Some(hinstance.into()),
                Some(raw as *const c_void),
            )
        };
        match hwnd {
            Ok(h) => {
                self.hwnd = Some(h);
                Some(h)
            }
            Err(_) => {
                // Creation failed before WM_NCDESTROY could reclaim the raw Rc.
                unsafe { drop(Rc::from_raw(raw)) };
                None
            }
        }
    }
}

impl Drop for TooltipPopup {
    fn drop(&mut self) {
        self.destroy();
    }
}

fn tooltip_colors(theme: ThemeMode) -> (u32, u32, u32) {
    // Returns (bg_bgr, border_bgr, text_bgr).
    match theme {
        ThemeMode::DarkGray => (0x0030_2D2B, 0x0054_4D4A, 0x00F4_F3F1),
        ThemeMode::DarkBlack => (0x0024_201F, 0x0045_3F3C, 0x00F4_F3F1),
        ThemeMode::Light => (0x00FF_FFFF, 0x00D4_CDC8, 0x001F_1F1F),
    }
}

fn create_ui_font(dpi: u32) -> HFONT {
    let mut lf = LOGFONTW {
        lfHeight: -layout::scale(12, dpi),
        lfWeight: FW_NORMAL.0 as i32,
        lfQuality: CLEARTYPE_QUALITY,
        ..Default::default()
    };
    let face: Vec<u16> = "Segoe UI".encode_utf16().collect();
    for (dst, &ch) in lf.lfFaceName.iter_mut().zip(face.iter()) {
        *dst = ch;
    }
    // SAFETY: valid initialized LOGFONTW struct.
    unsafe { CreateFontIndirectW(&lf) }
}

fn measure_text(wide: &mut [u16], dpi: u32, max_w: i32) -> (i32, i32) {
    // SAFETY: acquiring screen DC briefly for font measurement and releasing it immediately.
    unsafe {
        let hdc = GetDC(None);
        if hdc.is_invalid() {
            return (max_w.min(200), layout::scale(16, dpi));
        }
        let font = create_ui_font(dpi);
        let old = SelectObject(hdc, font.into());
        let mut rc = RECT {
            left: 0,
            top: 0,
            right: max_w,
            bottom: 0,
        };
        let _ = DrawTextW(
            hdc,
            wide,
            &mut rc,
            DT_CALCRECT | DT_LEFT | DT_NOPREFIX | DT_WORDBREAK,
        );
        let _ = SelectObject(hdc, old);
        let _ = DeleteObject(font.into());
        let _ = ReleaseDC(None, hdc);
        ((rc.right - rc.left).max(1), (rc.bottom - rc.top).max(1))
    }
}

fn clamp_to_monitor_work(x: i32, y: i32, w: i32, h: i32) -> (i32, i32) {
    // SAFETY: read-only monitor work-area query.
    unsafe {
        let mon = MonitorFromPoint(POINT { x, y }, MONITOR_DEFAULTTONEAREST);
        let mut mi = MONITORINFO {
            cbSize: std::mem::size_of::<MONITORINFO>() as u32,
            ..Default::default()
        };
        if GetMonitorInfoW(mon, &mut mi).as_bool() {
            let work = mi.rcWork;
            let cx = x.clamp(work.left + 4, (work.right - w - 4).max(work.left + 4));
            let cy = y.clamp(work.top + 4, (work.bottom - h - 4).max(work.top + 4));
            return (cx, cy);
        }
    }
    (x, y)
}

fn register_class() -> windows::core::Result<()> {
    static ONCE: Once = Once::new();
    let mut err: Option<windows::core::Error> = None;
    ONCE.call_once(|| {
        let res = unsafe {
            let hinstance = match GetModuleHandleW(None) {
                Ok(h) => h,
                Err(e) => {
                    err = Some(e);
                    return;
                }
            };
            let wc = WNDCLASSEXW {
                cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
                style: CS_DROPSHADOW,
                lpfnWndProc: Some(tooltip_wndproc),
                hInstance: hinstance.into(),
                hbrBackground: HBRUSH(std::ptr::null_mut()),
                lpszClassName: TOOLTIP_CLASS,
                ..Default::default()
            };
            if RegisterClassExW(&wc) == 0 {
                Err(windows::core::Error::from_thread())
            } else {
                Ok(())
            }
        };
        if let Err(e) = res {
            err = Some(e);
        }
    });
    match err {
        Some(e) => Err(e),
        None => Ok(()),
    }
}

unsafe extern "system" fn tooltip_wndproc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let cs = &*(lparam.0 as *const CREATESTRUCTW);
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, cs.lpCreateParams as usize as _);
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        WM_ERASEBKGND => LRESULT(1),
        WM_PAINT => {
            let mut ps = PAINTSTRUCT::default();
            let hdc = BeginPaint(hwnd, &mut ps);
            let ptr =
                GetWindowLongPtrW(hwnd, GWLP_USERDATA) as usize as *const RefCell<TooltipState>;
            if !ptr.is_null() {
                let state = (&*ptr).borrow();
                let mut rc = RECT::default();
                let _ = windows::Win32::UI::WindowsAndMessaging::GetClientRect(hwnd, &mut rc);
                let (bg_bgr, border_bgr, text_bgr) = tooltip_colors(state.theme);

                let bg_brush = CreateSolidBrush(COLORREF(bg_bgr));
                let border_pen = CreatePen(PS_SOLID, 1, COLORREF(border_bgr));
                let old_brush = SelectObject(hdc, bg_brush.into());
                let old_pen = SelectObject(hdc, border_pen.into());
                let _ = Rectangle(hdc, rc.left, rc.top, rc.right, rc.bottom);
                let _ = SelectObject(hdc, old_brush);
                let _ = SelectObject(hdc, old_pen);
                let _ = DeleteObject(bg_brush.into());
                let _ = DeleteObject(border_pen.into());

                let font = create_ui_font(state.dpi);
                let old_font = SelectObject(hdc, font.into());
                let _ = SetBkMode(hdc, TRANSPARENT);
                let _ = SetTextColor(hdc, COLORREF(text_bgr));
                let pad_x = layout::scale(PAD_X_DIP, state.dpi);
                let pad_y = layout::scale(PAD_Y_DIP, state.dpi);
                let mut text_rc = RECT {
                    left: rc.left + pad_x,
                    top: rc.top + pad_y,
                    right: (rc.right - pad_x).max(rc.left + pad_x),
                    bottom: (rc.bottom - pad_y).max(rc.top + pad_y),
                };
                let mut wide = state.text_wide.clone();
                let _ = DrawTextW(
                    hdc,
                    &mut wide,
                    &mut text_rc,
                    DT_LEFT | DT_NOPREFIX | DT_WORDBREAK | DT_END_ELLIPSIS,
                );
                let _ = SelectObject(hdc, old_font);
                let _ = DeleteObject(font.into());
            }
            let _ = EndPaint(hwnd, &ps);
            LRESULT(0)
        }
        WM_NCDESTROY => {
            let ptr =
                GetWindowLongPtrW(hwnd, GWLP_USERDATA) as usize as *const RefCell<TooltipState>;
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
            if !ptr.is_null() {
                drop(Rc::from_raw(ptr));
            }
            DefWindowProcW(hwnd, msg, wparam, lparam)
        }
        _ => DefWindowProcW(hwnd, msg, wparam, lparam),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn tooltip_colors_differ_between_dark_and_light_themes() {
        let (bg_d, _, txt_d) = tooltip_colors(ThemeMode::DarkGray);
        let (bg_l, _, txt_l) = tooltip_colors(ThemeMode::Light);
        assert_ne!(bg_d, bg_l);
        assert_ne!(txt_d, txt_l);
    }
}
