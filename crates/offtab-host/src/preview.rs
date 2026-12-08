//! Chrome-style tab hover card: the tab's name, where the file lives, and a live DWM thumbnail
//! of its Office window. Pure Win32/GDI + DWM; never takes focus or input
//! (`WS_EX_NOACTIVATE | WS_EX_TRANSPARENT`).

use std::cell::RefCell;
use std::ffi::c_void;
use std::rc::Rc;
use std::sync::Once;

use offtab_core::layout;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{COLORREF, HWND, LPARAM, LRESULT, POINT, RECT, WPARAM};
use windows::Win32::Graphics::Dwm::{
    DwmQueryThumbnailSourceSize, DwmRegisterThumbnail, DwmSetWindowAttribute,
    DwmUnregisterThumbnail, DwmUpdateThumbnailProperties, DWMWA_WINDOW_CORNER_PREFERENCE,
    DWMWCP_ROUND, DWM_THUMBNAIL_PROPERTIES, DWM_TNP_OPACITY, DWM_TNP_RECTDESTINATION,
    DWM_TNP_RECTSOURCE, DWM_TNP_SOURCECLIENTAREAONLY, DWM_TNP_VISIBLE,
};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, CreateFontIndirectW, CreatePen, CreateSolidBrush, DeleteObject, DrawTextW,
    EndPaint, FillRect, GetDC, GetMonitorInfoW, InvalidateRect, MonitorFromPoint, Rectangle,
    ReleaseDC, SelectObject, SetBkMode, SetTextColor, CLEARTYPE_QUALITY, DT_CALCRECT,
    DT_END_ELLIPSIS, DT_LEFT, DT_NOPREFIX, DT_PATH_ELLIPSIS, DT_SINGLELINE, DT_VCENTER, FW_NORMAL,
    FW_SEMIBOLD, HBRUSH, HFONT, LOGFONTW, MONITORINFO, MONITOR_DEFAULTTONEAREST, PAINTSTRUCT,
    PS_SOLID, TRANSPARENT,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::UI::WindowsAndMessaging::{
    CreateWindowExW, DefWindowProcW, DestroyWindow, GetClientRect, GetWindowLongPtrW, IsWindow,
    IsWindowVisible, RegisterClassExW, SetWindowLongPtrW, SetWindowPos, ShowWindow, CREATESTRUCTW,
    CS_DROPSHADOW, GWLP_USERDATA, HWND_TOPMOST, SWP_NOACTIVATE, SWP_SHOWWINDOW, SW_HIDE,
    WM_ERASEBKGND, WM_NCCREATE, WM_NCDESTROY, WM_PAINT, WNDCLASSEXW, WS_EX_NOACTIVATE,
    WS_EX_TOOLWINDOW, WS_EX_TOPMOST, WS_EX_TRANSPARENT, WS_POPUP,
};

use crate::render::ThemeMode;

const CARD_CLASS: PCWSTR = w!("OffTabPreviewCard");
const CARD_W_DIP: i32 = 264;
const PAD_DIP: i32 = 10;
const LINE_GAP_DIP: i32 = 2;
const THUMB_GAP_DIP: i32 = 8;
const THUMB_MAX_H_DIP: i32 = 150;
const TITLE_PT_DIP: i32 = 13;
const SUB_PT_DIP: i32 = 11;

/// What the hover card shows for one tab.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct TabPreview {
    /// Tab name as on the strip.
    pub title: String,
    /// Folder or web host of the file; empty when unknown.
    pub subtitle: String,
    /// Window to show a live thumbnail of; `None` for the tab already on screen.
    pub source: Option<isize>,
}

/// Card geometry in card-client pixels.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct CardLayout {
    w: i32,
    h: i32,
    title: layout::Rect,
    subtitle: Option<layout::Rect>,
    thumb: Option<layout::Rect>,
}

/// Lays the card out top to bottom: title, optional subtitle, optional thumbnail scaled to
/// the source's aspect ratio (as wide as the card, at most `THUMB_MAX_H_DIP` tall, centred).
fn card_layout(
    dpi: u32,
    title_h: i32,
    sub_h: Option<i32>,
    source: Option<(i32, i32)>,
) -> CardLayout {
    let w = layout::scale(CARD_W_DIP, dpi);
    let pad = layout::scale(PAD_DIP, dpi);
    let inner_w = w - 2 * pad;
    let title = layout::Rect {
        left: pad,
        top: pad,
        right: w - pad,
        bottom: pad + title_h,
    };
    let mut y = title.bottom;
    let subtitle = sub_h.map(|h| {
        let top = y + layout::scale(LINE_GAP_DIP, dpi);
        y = top + h;
        layout::Rect {
            left: pad,
            top,
            right: w - pad,
            bottom: y,
        }
    });
    let thumb = source.filter(|&(sw, sh)| sw > 0 && sh > 0).map(|(sw, sh)| {
        let max_h = layout::scale(THUMB_MAX_H_DIP, dpi);
        let mut tw = inner_w;
        let mut th = (i64::from(tw) * i64::from(sh) / i64::from(sw)) as i32;
        if th > max_h {
            th = max_h;
            tw = (i64::from(th) * i64::from(sw) / i64::from(sh)) as i32;
        }
        let top = y + layout::scale(THUMB_GAP_DIP, dpi);
        let left = pad + (inner_w - tw) / 2;
        y = top + th;
        layout::Rect {
            left,
            top,
            right: left + tw,
            bottom: y,
        }
    });
    CardLayout {
        w,
        h: y + pad,
        title,
        subtitle,
        thumb,
    }
}

struct CardState {
    title: Vec<u16>,
    subtitle: Vec<u16>,
    layout: Option<CardLayout>,
    dpi: u32,
    theme: ThemeMode,
}

/// One lazily created hover card per `Frame`.
pub struct PreviewCard {
    hwnd: Option<HWND>,
    thumb: Option<(isize, isize)>,
    state: Rc<RefCell<CardState>>,
}

impl PreviewCard {
    pub fn new() -> Self {
        Self {
            hwnd: None,
            thumb: None,
            state: Rc::new(RefCell::new(CardState {
                title: Vec::new(),
                subtitle: Vec::new(),
                layout: None,
                dpi: 96,
                theme: ThemeMode::DarkGray,
            })),
        }
    }

    pub fn is_visible(&self) -> bool {
        // SAFETY: read-only visibility query on an owned (possibly stale) handle.
        self.hwnd
            .is_some_and(|h| unsafe { IsWindow(Some(h)).as_bool() && IsWindowVisible(h).as_bool() })
    }

    /// Shows the card for `p` with its top-left corner at `(left, top)` (screen coordinates),
    /// kept inside the nearest monitor's work area.
    pub fn show(&mut self, p: &TabPreview, left: i32, top: i32, dpi: u32, theme: ThemeMode) {
        let title = p.title.trim();
        if title.is_empty() {
            self.hide();
            return;
        }
        let dpi = dpi.max(96);
        let Some(hwnd) = self.ensure_window() else {
            return;
        };

        // Live thumbnail of the tab's own window (even while DWM-cloaked).
        let source = p.source.map(|raw| HWND(raw as *mut c_void));
        let thumb_size = match source {
            Some(src) => self.attach_thumbnail(hwnd, src),
            None => {
                self.detach_thumbnail();
                None
            }
        };

        let title_w: Vec<u16> = title.encode_utf16().collect();
        let sub = p.subtitle.trim();
        let sub_w: Vec<u16> = sub.encode_utf16().collect();
        let title_h = line_height(dpi, TITLE_PT_DIP, true);
        let sub_h = (!sub_w.is_empty()).then(|| line_height(dpi, SUB_PT_DIP, false));
        let lay = card_layout(dpi, title_h, sub_h, thumb_size);

        {
            let mut s = self.state.borrow_mut();
            s.title = title_w;
            s.subtitle = sub_w;
            s.layout = Some(lay);
            s.dpi = dpi;
            s.theme = theme;
        }

        let (x, y) = clamp_to_monitor_work(left, top, lay.w, lay.h);
        // SAFETY: live card HWND; SWP_NOACTIVATE + WS_EX_NOACTIVATE never steals focus.
        unsafe {
            let _ = SetWindowPos(
                hwnd,
                Some(HWND_TOPMOST),
                x,
                y,
                lay.w,
                lay.h,
                SWP_NOACTIVATE | SWP_SHOWWINDOW,
            );
            let _ = InvalidateRect(Some(hwnd), None, false);
        }
        if let (Some((thumb, src_raw)), Some(dest)) = (self.thumb, lay.thumb) {
            let src = HWND(src_raw as *mut c_void);
            let (sw, sh) = thumb_size.unwrap_or_default();
            // Crop away the invisible resize borders so the picture is what the user sees.
            let i = crate::win::window::invisible_insets(src);
            let props = DWM_THUMBNAIL_PROPERTIES {
                dwFlags: DWM_TNP_RECTDESTINATION
                    | DWM_TNP_RECTSOURCE
                    | DWM_TNP_VISIBLE
                    | DWM_TNP_OPACITY
                    | DWM_TNP_SOURCECLIENTAREAONLY,
                rcDestination: to_win_rect(dest),
                rcSource: RECT {
                    left: i.left,
                    top: i.top,
                    right: sw + i.left,
                    bottom: sh + i.top,
                },
                opacity: 255,
                fVisible: true.into(),
                fSourceClientAreaOnly: false.into(),
            };
            // SAFETY: `thumb` is a live registration owned by this card; props is valid.
            let _ = unsafe { DwmUpdateThumbnailProperties(thumb, &props) };
        }
    }

    /// Registers (or keeps) a thumbnail of `src` on the card; returns the size of what is
    /// visible of `src`, or `None` when DWM cannot provide one.
    fn attach_thumbnail(&mut self, card: HWND, src: HWND) -> Option<(i32, i32)> {
        // SAFETY: read-only validity check of a foreign window handle.
        if !unsafe { IsWindow(Some(src)).as_bool() } {
            self.detach_thumbnail();
            return None;
        }
        let raw = src.0 as isize;
        if self.thumb.is_some_and(|(_, s)| s != raw) {
            self.detach_thumbnail();
        }
        if self.thumb.is_none() {
            // SAFETY: both handles are live top-level windows; the id is released in `detach`.
            let id = unsafe { DwmRegisterThumbnail(card, src) }.ok()?;
            self.thumb = Some((id, raw));
        }
        let (id, _) = self.thumb?;
        // SAFETY: `id` is a live registration owned by this card.
        let size = unsafe { DwmQueryThumbnailSourceSize(id) }.ok()?;
        let i = crate::win::window::invisible_insets(src);
        let w = size.cx - i.left - i.right;
        let h = size.cy - i.top - i.bottom;
        (w > 0 && h > 0).then_some((w, h))
    }

    fn detach_thumbnail(&mut self) {
        if let Some((id, _)) = self.thumb.take() {
            // SAFETY: releases a registration this card made.
            let _ = unsafe { DwmUnregisterThumbnail(id) };
        }
    }

    pub fn hide(&mut self) {
        self.detach_thumbnail();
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
        self.detach_thumbnail();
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
            // SAFETY: read-only validity check of an owned handle.
            if unsafe { IsWindow(Some(hwnd)).as_bool() } {
                return Some(hwnd);
            }
            self.hwnd = None;
            self.thumb = None;
        }
        register_class().ok()?;
        // SAFETY: module handle of this executable.
        let hinstance = unsafe { GetModuleHandleW(None).ok()? };
        let raw = Rc::into_raw(Rc::clone(&self.state));
        // SAFETY: registered class; `raw` is reclaimed in WM_NCDESTROY (or below on failure).
        let hwnd = unsafe {
            CreateWindowExW(
                WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_TOPMOST | WS_EX_TRANSPARENT,
                CARD_CLASS,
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
                let pref = DWMWCP_ROUND;
                // SAFETY: `pref` outlives the call and is exactly the size passed.
                let _ = unsafe {
                    DwmSetWindowAttribute(
                        h,
                        DWMWA_WINDOW_CORNER_PREFERENCE,
                        &pref as *const _ as *const c_void,
                        std::mem::size_of_val(&pref) as u32,
                    )
                };
                self.hwnd = Some(h);
                Some(h)
            }
            Err(_) => {
                // SAFETY: creation failed before WM_NCDESTROY could reclaim the raw Rc.
                unsafe { drop(Rc::from_raw(raw)) };
                None
            }
        }
    }
}

impl Drop for PreviewCard {
    fn drop(&mut self) {
        self.destroy();
    }
}

fn to_win_rect(r: layout::Rect) -> RECT {
    RECT {
        left: r.left,
        top: r.top,
        right: r.right,
        bottom: r.bottom,
    }
}

/// (background, border, title text, subtitle text, thumbnail backdrop) as BGR.
fn card_colors(theme: ThemeMode) -> (u32, u32, u32, u32, u32) {
    match theme {
        ThemeMode::DarkGray => (
            0x0030_2D2B,
            0x0054_4D4A,
            0x00F4_F3F1,
            0x00B3_AFAD,
            0x0024_2220,
        ),
        ThemeMode::DarkBlack => (
            0x0024_201F,
            0x0045_3F3C,
            0x00F4_F3F1,
            0x00AD_A9A6,
            0x0018_1615,
        ),
        ThemeMode::Light => (
            0x00FF_FFFF,
            0x00D4_CDC8,
            0x001F_1F1F,
            0x005C_5E60,
            0x00F0_EDEB,
        ),
    }
}

fn create_font(dpi: u32, size_dip: i32, bold: bool) -> HFONT {
    let mut lf = LOGFONTW {
        lfHeight: -layout::scale(size_dip, dpi),
        lfWeight: if bold { FW_SEMIBOLD.0 } else { FW_NORMAL.0 } as i32,
        lfQuality: CLEARTYPE_QUALITY,
        ..Default::default()
    };
    for (dst, ch) in lf.lfFaceName.iter_mut().zip("Segoe UI".encode_utf16()) {
        *dst = ch;
    }
    // SAFETY: valid initialized LOGFONTW struct.
    unsafe { CreateFontIndirectW(&lf) }
}

/// Height of one line of text in the given font.
fn line_height(dpi: u32, size_dip: i32, bold: bool) -> i32 {
    let fallback = layout::scale(size_dip + 5, dpi);
    // SAFETY: screen DC acquired and released here; font created and deleted here.
    unsafe {
        let hdc = GetDC(None);
        if hdc.is_invalid() {
            return fallback;
        }
        let font = create_font(dpi, size_dip, bold);
        let old = SelectObject(hdc, font.into());
        let mut sample: Vec<u16> = "Ágy".encode_utf16().collect();
        let mut rc = RECT::default();
        let _ = DrawTextW(
            hdc,
            &mut sample,
            &mut rc,
            DT_CALCRECT | DT_SINGLELINE | DT_NOPREFIX,
        );
        let _ = SelectObject(hdc, old);
        let _ = DeleteObject(font.into());
        let _ = ReleaseDC(None, hdc);
        let h = rc.bottom - rc.top;
        if h > 0 {
            h
        } else {
            fallback
        }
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
        // SAFETY: plain class registration with a static name and wndproc.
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
                lpfnWndProc: Some(card_wndproc),
                hInstance: hinstance.into(),
                hbrBackground: HBRUSH(std::ptr::null_mut()),
                lpszClassName: CARD_CLASS,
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

/// Paints background, border, title, subtitle and the thumbnail backdrop (DWM draws the
/// thumbnail itself on top of it).
unsafe fn paint_card(hwnd: HWND, state: &CardState) {
    let mut ps = PAINTSTRUCT::default();
    let hdc = BeginPaint(hwnd, &mut ps);
    let mut rc = RECT::default();
    let _ = GetClientRect(hwnd, &mut rc);
    let (bg, border, title_c, sub_c, backdrop) = card_colors(state.theme);

    let bg_brush = CreateSolidBrush(COLORREF(bg));
    let border_pen = CreatePen(PS_SOLID, 1, COLORREF(border));
    let old_brush = SelectObject(hdc, bg_brush.into());
    let old_pen = SelectObject(hdc, border_pen.into());
    let _ = Rectangle(hdc, rc.left, rc.top, rc.right, rc.bottom);
    let _ = SelectObject(hdc, old_brush);
    let _ = SelectObject(hdc, old_pen);
    let _ = DeleteObject(bg_brush.into());
    let _ = DeleteObject(border_pen.into());

    if let Some(lay) = state.layout {
        let _ = SetBkMode(hdc, TRANSPARENT);

        let font = create_font(state.dpi, TITLE_PT_DIP, true);
        let old_font = SelectObject(hdc, font.into());
        let _ = SetTextColor(hdc, COLORREF(title_c));
        let mut text = state.title.clone();
        let mut r = to_win_rect(lay.title);
        let _ = DrawTextW(
            hdc,
            &mut text,
            &mut r,
            DT_LEFT | DT_SINGLELINE | DT_VCENTER | DT_NOPREFIX | DT_END_ELLIPSIS,
        );
        let _ = SelectObject(hdc, old_font);
        let _ = DeleteObject(font.into());

        if let Some(sub_rect) = lay.subtitle {
            let font = create_font(state.dpi, SUB_PT_DIP, false);
            let old_font = SelectObject(hdc, font.into());
            let _ = SetTextColor(hdc, COLORREF(sub_c));
            let mut text = state.subtitle.clone();
            let mut r = to_win_rect(sub_rect);
            let _ = DrawTextW(
                hdc,
                &mut text,
                &mut r,
                DT_LEFT | DT_SINGLELINE | DT_VCENTER | DT_NOPREFIX | DT_PATH_ELLIPSIS,
            );
            let _ = SelectObject(hdc, old_font);
            let _ = DeleteObject(font.into());
        }

        if let Some(t) = lay.thumb {
            let brush = CreateSolidBrush(COLORREF(backdrop));
            let _ = FillRect(hdc, &to_win_rect(t), brush);
            let _ = DeleteObject(brush.into());
        }
    }
    let _ = EndPaint(hwnd, &ps);
}

unsafe extern "system" fn card_wndproc(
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
            let ptr = GetWindowLongPtrW(hwnd, GWLP_USERDATA) as usize as *const RefCell<CardState>;
            if ptr.is_null() {
                return DefWindowProcW(hwnd, msg, wparam, lparam);
            }
            paint_card(hwnd, &(*ptr).borrow());
            LRESULT(0)
        }
        WM_NCDESTROY => {
            let ptr = GetWindowLongPtrW(hwnd, GWLP_USERDATA) as usize as *const RefCell<CardState>;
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
    fn card_colors_differ_between_dark_and_light_themes() {
        let (bg_d, _, txt_d, _, _) = card_colors(ThemeMode::DarkGray);
        let (bg_l, _, txt_l, _, _) = card_colors(ThemeMode::Light);
        assert_ne!(bg_d, bg_l);
        assert_ne!(txt_d, txt_l);
    }

    #[test]
    fn text_only_card_has_title_and_padding() {
        let l = card_layout(96, 18, None, None);
        assert_eq!(l.w, CARD_W_DIP);
        assert_eq!(l.title.top, PAD_DIP);
        assert_eq!(l.h, PAD_DIP + 18 + PAD_DIP);
        assert!(l.subtitle.is_none() && l.thumb.is_none());
    }

    #[test]
    fn wide_source_fills_the_card_width() {
        // A 2:1 window: as wide as the card, height by aspect ratio (under the cap).
        let l = card_layout(96, 18, Some(15), Some((2000, 1000)));
        let t = l.thumb.unwrap();
        let inner = CARD_W_DIP - 2 * PAD_DIP;
        assert_eq!(t.width(), inner);
        assert_eq!(t.height(), inner / 2);
        assert_eq!(t.top, l.subtitle.unwrap().bottom + THUMB_GAP_DIP);
        assert_eq!(l.h, t.bottom + PAD_DIP);
    }

    #[test]
    fn tall_source_is_capped_and_centred() {
        let l = card_layout(96, 18, None, Some((1000, 2000)));
        let t = l.thumb.unwrap();
        assert_eq!(t.height(), THUMB_MAX_H_DIP);
        assert_eq!(t.width(), THUMB_MAX_H_DIP / 2);
        let inner = CARD_W_DIP - 2 * PAD_DIP;
        assert_eq!(t.left, PAD_DIP + (inner - t.width()) / 2);
    }

    #[test]
    fn layout_scales_with_dpi() {
        let l = card_layout(192, 36, None, None);
        assert_eq!(l.w, 2 * CARD_W_DIP);
        assert_eq!(l.title.left, 2 * PAD_DIP);
    }
}
