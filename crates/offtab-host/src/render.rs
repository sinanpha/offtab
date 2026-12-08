use std::cell::RefCell;
use std::ffi::c_void;
use std::rc::{Rc, Weak};

use offtab_core::app::AppKind;
use offtab_core::layout::{self, Hit, BUTTON_W_DIP, STRIP_HEIGHT_DIP, TAB_CLOSE_W_DIP};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{COLORREF, D2DERR_RECREATE_TARGET, RECT};
use windows::Win32::Graphics::Direct2D::Common::{
    D2D1_ALPHA_MODE_IGNORE, D2D1_COLOR_F, D2D1_FIGURE_BEGIN_FILLED, D2D1_FIGURE_END_CLOSED,
    D2D1_PIXEL_FORMAT, D2D_RECT_F, D2D_SIZE_F,
};
use windows::Win32::Graphics::Direct2D::{
    D2D1CreateFactory, ID2D1DCRenderTarget, ID2D1Factory, ID2D1PathGeometry, ID2D1SolidColorBrush,
    D2D1_ANTIALIAS_MODE_PER_PRIMITIVE, D2D1_ARC_SEGMENT, D2D1_ARC_SIZE_SMALL,
    D2D1_DRAW_TEXT_OPTIONS_CLIP, D2D1_ELLIPSE, D2D1_FACTORY_TYPE_SINGLE_THREADED,
    D2D1_RENDER_TARGET_PROPERTIES, D2D1_RENDER_TARGET_TYPE_SOFTWARE, D2D1_RENDER_TARGET_USAGE_NONE,
    D2D1_ROUNDED_RECT, D2D1_SWEEP_DIRECTION_CLOCKWISE, D2D1_SWEEP_DIRECTION_COUNTER_CLOCKWISE,
};
use windows::Win32::Graphics::DirectWrite::{
    DWriteCreateFactory, IDWriteFactory, IDWriteTextFormat, DWRITE_FACTORY_TYPE_SHARED,
    DWRITE_FONT_STRETCH_NORMAL, DWRITE_FONT_STYLE_NORMAL, DWRITE_FONT_WEIGHT_BOLD,
    DWRITE_FONT_WEIGHT_MEDIUM, DWRITE_FONT_WEIGHT_NORMAL, DWRITE_MEASURING_MODE_NATURAL,
    DWRITE_PARAGRAPH_ALIGNMENT_CENTER, DWRITE_TEXT_ALIGNMENT_CENTER, DWRITE_TEXT_ALIGNMENT_LEADING,
    DWRITE_TRIMMING, DWRITE_TRIMMING_GRANULARITY_CHARACTER, DWRITE_WORD_WRAPPING_NO_WRAP,
};
use windows::Win32::Graphics::Dxgi::Common::DXGI_FORMAT_B8G8R8A8_UNORM;
use windows::Win32::Graphics::Gdi::{
    BitBlt, CreateCompatibleBitmap, CreateCompatibleDC, CreateSolidBrush, DeleteDC, DeleteObject,
    FillRect, SelectObject, HBITMAP, HBRUSH, HDC, HGDIOBJ, SRCCOPY,
};
use windows::Win32::System::Registry::{RegGetValueW, HKEY_CURRENT_USER, RRF_RT_REG_DWORD};
use windows_numerics::Vector2;

/// Visual theme matching Microsoft Office's UI Theme (Dark Gray, Black, or Light).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum ThemeMode {
    DarkGray,
    DarkBlack,
    Light,
}

#[derive(Clone, Copy)]
struct Palette {
    strip_bg: D2D1_COLOR_F,
    active_bg: D2D1_COLOR_F,
    detached_bg: D2D1_COLOR_F,
    hover_pill: D2D1_COLOR_F,
    close_circle_hover: D2D1_COLOR_F,
    btn_hover: D2D1_COLOR_F,
    close_group_red: D2D1_COLOR_F,
    divider: D2D1_COLOR_F,
    bottom_hairline: D2D1_COLOR_F,
    text_active: D2D1_COLOR_F,
    text_inactive: D2D1_COLOR_F,
    text_detached: D2D1_COLOR_F,
    glyph: D2D1_COLOR_F,
    glyph_bright: D2D1_COLOR_F,
    badge_detached: D2D1_COLOR_F,
    border_bgr: u32,
    demo_body_bgr: u32,
}

impl Palette {
    fn for_theme(mode: ThemeMode) -> Self {
        match mode {
            // Matches Office Dark Gray (#444444 header) + modern Chrome Dark strip (#1F2024).
            ThemeMode::DarkGray => Self {
                strip_bg: rgb(0x1F, 0x20, 0x24),
                active_bg: rgb(0x44, 0x44, 0x44),
                detached_bg: rgb(0x26, 0x28, 0x2C),
                hover_pill: rgb(0x2F, 0x31, 0x36),
                close_circle_hover: rgb(0x5C, 0x60, 0x66),
                btn_hover: rgb(0x32, 0x35, 0x3B),
                close_group_red: rgb(0xC4, 0x2B, 0x1C),
                divider: rgb(0x3C, 0x3F, 0x45),
                bottom_hairline: rgb(0x34, 0x36, 0x3B),
                text_active: rgb(0xF1, 0xF3, 0xF4),
                text_inactive: rgb(0xBD, 0xC1, 0xC6),
                text_detached: rgb(0x78, 0x7C, 0x82),
                glyph: rgb(0xC4, 0xC7, 0xC5),
                glyph_bright: rgb(0xFF, 0xFF, 0xFF),
                badge_detached: rgb(0x5A, 0x5E, 0x66),
                border_bgr: 0x0024_201F,
                demo_body_bgr: 0x0044_4444,
            },
            // Matches Office Black (#2B2D30 header) + deep Chrome Dark (#18191C).
            ThemeMode::DarkBlack => Self {
                strip_bg: rgb(0x18, 0x19, 0x1C),
                active_bg: rgb(0x2B, 0x2D, 0x30),
                detached_bg: rgb(0x21, 0x23, 0x27),
                hover_pill: rgb(0x26, 0x28, 0x2D),
                close_circle_hover: rgb(0x4A, 0x4E, 0x54),
                btn_hover: rgb(0x2C, 0x2E, 0x33),
                close_group_red: rgb(0xC4, 0x2B, 0x1C),
                divider: rgb(0x38, 0x3B, 0x40),
                bottom_hairline: rgb(0x2A, 0x2C, 0x30),
                text_active: rgb(0xF1, 0xF3, 0xF4),
                text_inactive: rgb(0xBD, 0xC1, 0xC6),
                text_detached: rgb(0x74, 0x78, 0x7E),
                glyph: rgb(0xC4, 0xC7, 0xC5),
                glyph_bright: rgb(0xFF, 0xFF, 0xFF),
                badge_detached: rgb(0x52, 0x56, 0x5E),
                border_bgr: 0x001C_1918,
                demo_body_bgr: 0x0030_2D2B,
            },
            // Matches Office Colorful/White + modern Chrome Light.
            ThemeMode::Light => Self {
                strip_bg: rgb(0xDE, 0xE1, 0xE6),
                active_bg: rgb(0xFF, 0xFF, 0xFF),
                detached_bg: rgb(0xD5, 0xD9, 0xE0),
                hover_pill: rgb(0xCD, 0xD2, 0xDA),
                close_circle_hover: rgb(0xD0, 0xD4, 0xDA),
                btn_hover: rgb(0xCB, 0xD0, 0xD8),
                close_group_red: rgb(0xE8, 0x11, 0x23),
                divider: rgb(0xB6, 0xBC, 0xC6),
                bottom_hairline: rgb(0xC8, 0xCD, 0xD4),
                text_active: rgb(0x1F, 0x1F, 0x1F),
                text_inactive: rgb(0x4A, 0x4F, 0x55),
                text_detached: rgb(0x8C, 0x92, 0x99),
                glyph: rgb(0x4A, 0x4F, 0x55),
                glyph_bright: rgb(0xFF, 0xFF, 0xFF),
                badge_detached: rgb(0x9A, 0xA0, 0xA6),
                border_bgr: 0x00E6_E1DE,
                demo_body_bgr: 0x00FF_FFFF,
            },
        }
    }
}

pub(crate) fn theme_from_registry_values(
    office_ui_theme: Option<u32>,
    apps_use_light: Option<u32>,
) -> ThemeMode {
    match office_ui_theme {
        Some(3) => ThemeMode::DarkGray,
        Some(4) => ThemeMode::DarkBlack,
        Some(0) | Some(5) => ThemeMode::Light,
        // 6 = "Use system setting", or unset -> fall back to Windows AppsUseLightTheme.
        _ => match apps_use_light {
            Some(0) => ThemeMode::DarkGray,
            _ => ThemeMode::Light,
        },
    }
}

fn detect_theme() -> ThemeMode {
    let office_theme =
        read_hkcu_dword(w!(r"Software\Microsoft\Office\16.0\Common"), w!("UI Theme"));
    let apps_light = read_hkcu_dword(
        w!(r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"),
        w!("AppsUseLightTheme"),
    );
    theme_from_registry_values(office_theme, apps_light)
}

fn read_hkcu_dword(subkey: PCWSTR, value: PCWSTR) -> Option<u32> {
    let mut data: u32 = 0;
    let mut bytes = std::mem::size_of::<u32>() as u32;
    // SAFETY: `data` is valid for `bytes` bytes; read-only HKCU DWORD query.
    let res = unsafe {
        RegGetValueW(
            HKEY_CURRENT_USER,
            subkey,
            value,
            RRF_RT_REG_DWORD,
            None,
            Some(&mut data as *mut u32 as *mut c_void),
            Some(&mut bytes),
        )
    };
    if res.is_ok() {
        Some(data)
    } else {
        None
    }
}

struct Brushes {
    active_bg: ID2D1SolidColorBrush,
    detached_bg: ID2D1SolidColorBrush,
    hover_pill: ID2D1SolidColorBrush,
    close_circle_hover: ID2D1SolidColorBrush,
    btn_hover: ID2D1SolidColorBrush,
    close_group_red: ID2D1SolidColorBrush,
    accent: ID2D1SolidColorBrush,
    badge_detached: ID2D1SolidColorBrush,
    divider: ID2D1SolidColorBrush,
    bottom_hairline: ID2D1SolidColorBrush,
    text_active: ID2D1SolidColorBrush,
    text_inactive: ID2D1SolidColorBrush,
    text_detached: ID2D1SolidColorBrush,
    glyph: ID2D1SolidColorBrush,
    glyph_bright: ID2D1SolidColorBrush,
}

impl Brushes {
    fn new(rt: &ID2D1DCRenderTarget, app: AppKind, p: Palette) -> windows::core::Result<Self> {
        // SAFETY: creating solid color brushes on the live DC render target.
        unsafe {
            Ok(Self {
                active_bg: rt.CreateSolidColorBrush(&p.active_bg, None)?,
                detached_bg: rt.CreateSolidColorBrush(&p.detached_bg, None)?,
                hover_pill: rt.CreateSolidColorBrush(&p.hover_pill, None)?,
                close_circle_hover: rt.CreateSolidColorBrush(&p.close_circle_hover, None)?,
                btn_hover: rt.CreateSolidColorBrush(&p.btn_hover, None)?,
                close_group_red: rt.CreateSolidColorBrush(&p.close_group_red, None)?,
                accent: rt.CreateSolidColorBrush(&accent_color(app), None)?,
                badge_detached: rt.CreateSolidColorBrush(&p.badge_detached, None)?,
                divider: rt.CreateSolidColorBrush(&p.divider, None)?,
                bottom_hairline: rt.CreateSolidColorBrush(&p.bottom_hairline, None)?,
                text_active: rt.CreateSolidColorBrush(&p.text_active, None)?,
                text_inactive: rt.CreateSolidColorBrush(&p.text_inactive, None)?,
                text_detached: rt.CreateSolidColorBrush(&p.text_detached, None)?,
                glyph: rt.CreateSolidColorBrush(&p.glyph, None)?,
                glyph_bright: rt.CreateSolidColorBrush(&p.glyph_bright, None)?,
            })
        }
    }
}

struct StripBackbuffer {
    dc: HDC,
    bmp: HBITMAP,
    old_obj: HGDIOBJ,
    size: (i32, i32),
}

impl StripBackbuffer {
    fn ensure(slot: &mut Option<Self>, ref_dc: HDC, w: i32, h: i32) -> Option<HDC> {
        if let Some(buf) = slot.as_ref() {
            if buf.size == (w, h) {
                return Some(buf.dc);
            }
        }
        *slot = None;
        // SAFETY: creating a small memory DC + compatible bitmap sized strictly to the strip.
        unsafe {
            let dc = CreateCompatibleDC(Some(ref_dc));
            if dc.is_invalid() {
                return None;
            }
            let bmp = CreateCompatibleBitmap(ref_dc, w, h);
            if bmp.is_invalid() {
                let _ = DeleteDC(dc);
                return None;
            }
            let old_obj = SelectObject(dc, bmp.into());
            *slot = Some(Self {
                dc,
                bmp,
                old_obj,
                size: (w, h),
            });
            Some(dc)
        }
    }
}

impl Drop for StripBackbuffer {
    fn drop(&mut self) {
        // SAFETY: restore original bitmap before deleting our compatible bitmap and DC.
        unsafe {
            let _ = SelectObject(self.dc, self.old_obj);
            let _ = DeleteObject(self.bmp.into());
            let _ = DeleteDC(self.dc);
        }
    }
}

struct SharedFactories {
    d2d: ID2D1Factory,
    dwrite: IDWriteFactory,
}

thread_local! {
    /// Shares one Direct2D + DirectWrite factory across all active `Frame`s on the UI thread.
    /// Stored as a `Weak` so COM objects are always released deterministically when the last
    /// `TabStripRenderer` drops, never during CRT thread teardown.
    static SHARED_FACTORIES: RefCell<Weak<SharedFactories>> = const { RefCell::new(Weak::new()) };
}

fn shared_factories() -> windows::core::Result<Rc<SharedFactories>> {
    SHARED_FACTORIES.with(|slot| {
        if let Some(existing) = slot.borrow().upgrade() {
            return Ok(existing);
        }
        // SAFETY: creating single-threaded D2D factory + shared DirectWrite factory on UI thread.
        let d2d: ID2D1Factory =
            unsafe { D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, None)? };
        // SAFETY: shared DirectWrite factory creation is thread-safe.
        let dwrite: IDWriteFactory = unsafe { DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED)? };
        let rc = Rc::new(SharedFactories { d2d, dwrite });
        *slot.borrow_mut() = Rc::downgrade(&rc);
        Ok(rc)
    })
}

type ActiveGeoKey = (i32, i32, i32, u32, bool, bool);

/// Direct2D + DirectWrite renderer for one application's modern Chrome-style tab strip.
///
/// Automatically follows Microsoft Office's UI Theme (Dark Gray, Black, or Light) and
/// renders strictly into a strip-sized `(strip_w × strip_h)` memory DC via a software
/// `ID2D1DCRenderTarget` (avoiding hardware D3D11/DXGI GPU driver initialization overhead).
pub struct TabStripRenderer {
    app: AppKind,
    theme: ThemeMode,
    palette: Palette,
    factories: Rc<SharedFactories>,
    target: Option<ID2D1DCRenderTarget>,
    brushes: Option<Brushes>,
    backbuffer: Option<StripBackbuffer>,
    gdi_border_brush: HBRUSH,
    gdi_demo_bg_brush: HBRUSH,
    text_format: Option<IDWriteTextFormat>,
    text_format_active: Option<IDWriteTextFormat>,
    badge_format: Option<IDWriteTextFormat>,
    text_format_dpi: u32,
    hover: Hit,
    drop_indicator: Option<usize>,
    /// Per strip position: px each tab is drawn away from its slot (sliding animation).
    slide: Vec<i32>,
    /// Tab painted last, above its neighbours (the one being dragged).
    raised: Option<usize>,
    active_geo_cache: Option<(ActiveGeoKey, ID2D1PathGeometry)>,
    title_wide_buf: Vec<u16>,
}

impl TabStripRenderer {
    pub fn new(app: AppKind) -> windows::core::Result<Self> {
        let theme = detect_theme();
        let palette = Palette::for_theme(theme);
        let factories = shared_factories()?;
        // SAFETY: creating two small cached GDI solid brushes (BGR format).
        let gdi_border_brush = unsafe { CreateSolidBrush(COLORREF(palette.border_bgr)) };
        let gdi_demo_bg_brush = unsafe { CreateSolidBrush(COLORREF(palette.demo_body_bgr)) };
        Ok(Self {
            app,
            theme,
            palette,
            factories,
            target: None,
            brushes: None,
            backbuffer: None,
            gdi_border_brush,
            gdi_demo_bg_brush,
            text_format: None,
            text_format_active: None,
            badge_format: None,
            text_format_dpi: 0,
            hover: Hit::Nothing,
            drop_indicator: None,
            slide: Vec::new(),
            raised: None,
            active_geo_cache: None,
            title_wide_buf: Vec::new(),
        })
    }

    pub fn refresh_theme(&mut self) {
        let next = detect_theme();
        if next == self.theme {
            return;
        }
        self.theme = next;
        self.palette = Palette::for_theme(next);
        self.brushes = None;
        // SAFETY: replacing cached GDI brushes with new theme colors.
        unsafe {
            if !self.gdi_border_brush.is_invalid() {
                let _ = DeleteObject(self.gdi_border_brush.into());
            }
            if !self.gdi_demo_bg_brush.is_invalid() {
                let _ = DeleteObject(self.gdi_demo_bg_brush.into());
            }
            self.gdi_border_brush = CreateSolidBrush(COLORREF(self.palette.border_bgr));
            self.gdi_demo_bg_brush = CreateSolidBrush(COLORREF(self.palette.demo_body_bgr));
        }
    }

    pub fn theme(&self) -> ThemeMode {
        self.theme
    }

    pub fn set_hover(&mut self, hit: Hit) {
        self.hover = hit;
    }

    pub fn set_drop_indicator(&mut self, slot: Option<usize>) {
        self.drop_indicator = slot;
    }

    /// Draw offsets of sliding tabs and the tab to paint on top (see `layout::TabSlide`).
    pub fn set_slide(&mut self, offsets: Vec<i32>, raised: Option<usize>) {
        self.slide = offsets;
        self.raised = raised;
    }

    #[allow(clippy::too_many_arguments)]
    pub fn draw(
        &mut self,
        hdc: HDC,
        titles: &[String],
        detached: &[bool],
        active: Option<usize>,
        scroll_x: i32,
        dpi: u32,
        size: (i32, i32),
        border_px: i32,
        hollow_body: bool,
        maximized: bool,
    ) {
        let (strip_w, total_h) = size;
        if strip_w <= 0 || total_h <= 0 {
            return;
        }
        let dpi = dpi.max(1);
        let strip_h = layout::scale(STRIP_HEIGHT_DIP, dpi).clamp(1, total_h);

        if self.ensure_target().is_err() {
            return;
        }
        if self.ensure_text_formats(dpi).is_err() {
            return;
        }
        let Some(mem_dc) = StripBackbuffer::ensure(&mut self.backbuffer, hdc, strip_w, strip_h)
        else {
            return;
        };

        // Pre-build/reuse the active tab's Chrome path geometry so hover/redraw frames
        // allocate zero Direct2D path geometry COM objects.
        let sl = layout::strip_layout(strip_w, titles.len(), dpi, scroll_x);
        if let Some(active_idx) = active {
            if active_idx < titles.len() {
                let x0 = sl.tabs_left + (active_idx as i32).saturating_mul(sl.tab_w) - sl.scroll_x
                    + self.slide.get(active_idx).copied().unwrap_or(0);
                let x1 = x0.saturating_add(sl.tab_w);
                if x1 > sl.tabs_left && x0 < sl.tabs_right {
                    let align_left_border = !sl.overflowing && border_px > 0 && active_idx == 0;
                    let geo_x0 = if align_left_border {
                        x0.max(border_px)
                    } else {
                        x0
                    };
                    let has_left_flare = !align_left_border && (active_idx > 0 || sl.overflowing);
                    self.ensure_active_geometry(geo_x0, x1, strip_h, dpi, has_left_flare, true);
                }
            }
        }

        let bind_rect = RECT {
            left: 0,
            top: 0,
            right: strip_w,
            bottom: strip_h,
        };

        let result = {
            let Some(rt) = self.target.as_ref() else {
                return;
            };
            let Some(brushes) = self.brushes.as_ref() else {
                return;
            };
            let (Some(text_fmt), Some(active_fmt), Some(badge_fmt)) = (
                self.text_format.as_ref(),
                self.text_format_active.as_ref(),
                self.badge_format.as_ref(),
            ) else {
                return;
            };
            let active_geo = self.active_geo_cache.as_ref().map(|(_, g)| g);

            // SAFETY: binding DC render target to the valid strip-sized memory DC.
            if unsafe { rt.BindDC(mem_dc, &bind_rect) }.is_err() {
                return;
            }

            paint_strip(
                self.app,
                &self.palette,
                self.hover,
                self.drop_indicator,
                rt,
                brushes,
                text_fmt,
                active_fmt,
                badge_fmt,
                active_geo,
                &mut self.title_wide_buf,
                titles,
                detached,
                active,
                &self.slide,
                self.raised,
                sl,
                border_px,
                dpi,
                strip_w,
                strip_h,
                maximized,
            )
        };
        match result {
            Ok(()) => {
                // SAFETY: blitting the freshly rendered strip from memory DC to window paint DC.
                let _ = unsafe { BitBlt(hdc, 0, 0, strip_w, strip_h, Some(mem_dc), 0, 0, SRCCOPY) };
            }
            Err(e) if e.code() == D2DERR_RECREATE_TARGET => {
                self.brushes = None;
                self.target = None;
                self.active_geo_cache = None;
            }
            Err(_) => {}
        }

        if total_h > strip_h {
            if !hollow_body {
                let body = RECT {
                    left: 0,
                    top: strip_h,
                    right: strip_w,
                    bottom: total_h,
                };
                // SAFETY: painting `--demo` preview body background on live paint DC.
                unsafe {
                    FillRect(hdc, &body, self.gdi_demo_bg_brush);
                }
            } else if border_px > 0 {
                let left_r = RECT {
                    left: 0,
                    top: strip_h,
                    right: border_px.min(strip_w),
                    bottom: total_h,
                };
                let right_r = RECT {
                    left: (strip_w - border_px).max(0),
                    top: strip_h,
                    right: strip_w,
                    bottom: total_h,
                };
                let bottom_r = RECT {
                    left: 0,
                    top: (total_h - border_px).max(strip_h),
                    right: strip_w,
                    bottom: total_h,
                };
                // SAFETY: painting only the 3 thin resize borders around the hollow cutout.
                unsafe {
                    FillRect(hdc, &left_r, self.gdi_border_brush);
                    FillRect(hdc, &right_r, self.gdi_border_brush);
                    FillRect(hdc, &bottom_r, self.gdi_border_brush);
                }
            }
        }
    }

    fn ensure_target(&mut self) -> windows::core::Result<()> {
        if self.target.is_none() {
            let props = D2D1_RENDER_TARGET_PROPERTIES {
                // Software DC target rasterizes directly into the strip memory DC without
                // initializing Direct3D 11 / DXGI / GPU driver DLLs or worker threads.
                r#type: D2D1_RENDER_TARGET_TYPE_SOFTWARE,
                pixelFormat: D2D1_PIXEL_FORMAT {
                    format: DXGI_FORMAT_B8G8R8A8_UNORM,
                    alphaMode: D2D1_ALPHA_MODE_IGNORE,
                },
                dpiX: 96.0,
                dpiY: 96.0,
                usage: D2D1_RENDER_TARGET_USAGE_NONE,
                ..Default::default()
            };
            // SAFETY: creating a lightweight software DC render target on the UI thread.
            let rt = unsafe { self.factories.d2d.CreateDCRenderTarget(&props)? };
            self.target = Some(rt);
            self.brushes = None;
        }
        if self.brushes.is_none() {
            if let Some(rt) = self.target.as_ref() {
                self.brushes = Some(Brushes::new(rt, self.app, self.palette)?);
            }
        }
        Ok(())
    }

    fn ensure_text_formats(&mut self, dpi: u32) -> windows::core::Result<()> {
        if self.text_format.is_some()
            && self.text_format_active.is_some()
            && self.badge_format.is_some()
            && self.text_format_dpi == dpi
        {
            return Ok(());
        }
        let scale_f = dpi as f32 / 96.0;
        let font_px = 12.0_f32 * scale_f;
        let badge_px = 9.5_f32 * scale_f;
        let dwrite = &self.factories.dwrite;

        let make_tab_fmt = |weight| -> windows::core::Result<IDWriteTextFormat> {
            // SAFETY: valid DirectWrite factory and static wide strings.
            let fmt = unsafe {
                dwrite.CreateTextFormat(
                    w!("Segoe UI"),
                    None,
                    weight,
                    DWRITE_FONT_STYLE_NORMAL,
                    DWRITE_FONT_STRETCH_NORMAL,
                    font_px,
                    w!(""),
                )?
            };
            // SAFETY: configuring freshly created text format on the UI thread.
            unsafe {
                fmt.SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP)?;
                fmt.SetTextAlignment(DWRITE_TEXT_ALIGNMENT_LEADING)?;
                fmt.SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_CENTER)?;
                let sign = dwrite.CreateEllipsisTrimmingSign(&fmt)?;
                let trimming = DWRITE_TRIMMING {
                    granularity: DWRITE_TRIMMING_GRANULARITY_CHARACTER,
                    delimiter: 0,
                    delimiterCount: 0,
                };
                fmt.SetTrimming(&trimming, Some(&sign))?;
            }
            Ok(fmt)
        };

        let badge = unsafe {
            let fmt = dwrite.CreateTextFormat(
                w!("Segoe UI"),
                None,
                DWRITE_FONT_WEIGHT_BOLD,
                DWRITE_FONT_STYLE_NORMAL,
                DWRITE_FONT_STRETCH_NORMAL,
                badge_px,
                w!(""),
            )?;
            fmt.SetWordWrapping(DWRITE_WORD_WRAPPING_NO_WRAP)?;
            fmt.SetTextAlignment(DWRITE_TEXT_ALIGNMENT_CENTER)?;
            fmt.SetParagraphAlignment(DWRITE_PARAGRAPH_ALIGNMENT_CENTER)?;
            fmt
        };

        self.text_format = Some(make_tab_fmt(DWRITE_FONT_WEIGHT_NORMAL)?);
        self.text_format_active = Some(make_tab_fmt(DWRITE_FONT_WEIGHT_MEDIUM)?);
        self.badge_format = Some(badge);
        self.text_format_dpi = dpi;
        Ok(())
    }

    fn ensure_active_geometry(
        &mut self,
        x0: i32,
        x1: i32,
        strip_h: i32,
        dpi: u32,
        has_left_flare: bool,
        has_right_flare: bool,
    ) {
        let key: ActiveGeoKey = (x0, x1, strip_h, dpi, has_left_flare, has_right_flare);
        if self
            .active_geo_cache
            .as_ref()
            .is_some_and(|(k, _)| *k == key)
        {
            return;
        }
        let scale_f = (dpi as f32 / 96.0).max(1.0);
        let top_margin = 4.0 * scale_f;
        let tab_r_top = 8.0 * scale_f;
        let tab_r_flare = 7.0 * scale_f;
        let left_flare = if has_left_flare { tab_r_flare } else { 0.0 };
        let right_flare = if has_right_flare { tab_r_flare } else { 0.0 };
        if let Ok(geo) = self.build_chrome_tab_geometry(
            x0 as f32,
            x1 as f32,
            top_margin,
            strip_h as f32,
            tab_r_top,
            right_flare,
            left_flare,
        ) {
            self.active_geo_cache = Some((key, geo));
        }
    }

    fn build_chrome_tab_geometry(
        &self,
        x0: f32,
        x1: f32,
        y_top: f32,
        y_bot: f32,
        r_top: f32,
        r_flare: f32,
        left_flare: f32,
    ) -> windows::core::Result<ID2D1PathGeometry> {
        let w = (x1 - x0).max(2.0);
        let h = (y_bot - y_top).max(2.0);
        let rt = r_top.min(w * 0.45).min(h * 0.45);
        let rf_r = r_flare.min(h * 0.45);
        let rf_l = left_flare.min(h * 0.45);

        // SAFETY: creating a single-pass closed path geometry on the UI thread's D2D factory.
        unsafe {
            let geo = self.factories.d2d.CreatePathGeometry()?;
            let sink = geo.Open()?;

            if rf_l > 0.5 {
                sink.BeginFigure(pt(x0 - rf_l, y_bot), D2D1_FIGURE_BEGIN_FILLED);
                sink.AddArc(&D2D1_ARC_SEGMENT {
                    point: pt(x0, y_bot - rf_l),
                    size: D2D_SIZE_F {
                        width: rf_l,
                        height: rf_l,
                    },
                    rotationAngle: 0.0,
                    sweepDirection: D2D1_SWEEP_DIRECTION_COUNTER_CLOCKWISE,
                    arcSize: D2D1_ARC_SIZE_SMALL,
                });
            } else {
                sink.BeginFigure(pt(x0, y_bot), D2D1_FIGURE_BEGIN_FILLED);
            }

            sink.AddLine(pt(x0, y_top + rt));
            sink.AddArc(&D2D1_ARC_SEGMENT {
                point: pt(x0 + rt, y_top),
                size: D2D_SIZE_F {
                    width: rt,
                    height: rt,
                },
                rotationAngle: 0.0,
                sweepDirection: D2D1_SWEEP_DIRECTION_CLOCKWISE,
                arcSize: D2D1_ARC_SIZE_SMALL,
            });
            sink.AddLine(pt(x1 - rt, y_top));
            sink.AddArc(&D2D1_ARC_SEGMENT {
                point: pt(x1, y_top + rt),
                size: D2D_SIZE_F {
                    width: rt,
                    height: rt,
                },
                rotationAngle: 0.0,
                sweepDirection: D2D1_SWEEP_DIRECTION_CLOCKWISE,
                arcSize: D2D1_ARC_SIZE_SMALL,
            });

            if rf_r > 0.5 {
                sink.AddLine(pt(x1, y_bot - rf_r));
                sink.AddArc(&D2D1_ARC_SEGMENT {
                    point: pt(x1 + rf_r, y_bot),
                    size: D2D_SIZE_F {
                        width: rf_r,
                        height: rf_r,
                    },
                    rotationAngle: 0.0,
                    sweepDirection: D2D1_SWEEP_DIRECTION_COUNTER_CLOCKWISE,
                    arcSize: D2D1_ARC_SIZE_SMALL,
                });
            } else {
                sink.AddLine(pt(x1, y_bot));
            }

            sink.EndFigure(D2D1_FIGURE_END_CLOSED);
            sink.Close()?;
            Ok(geo)
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn paint_strip(
    app: AppKind,
    palette: &Palette,
    hover: Hit,
    drop_indicator: Option<usize>,
    rt: &ID2D1DCRenderTarget,
    brushes: &Brushes,
    text_format: &IDWriteTextFormat,
    active_format: &IDWriteTextFormat,
    badge_format: &IDWriteTextFormat,
    active_geo: Option<&ID2D1PathGeometry>,
    title_wide_buf: &mut Vec<u16>,
    titles: &[String],
    detached: &[bool],
    active: Option<usize>,
    slide: &[i32],
    raised: Option<usize>,
    sl: layout::StripLayout,
    border_px: i32,
    dpi: u32,
    strip_w: i32,
    strip_h: i32,
    maximized: bool,
) -> windows::core::Result<()> {
    let btn = layout::scale(BUTTON_W_DIP, dpi);
    let tw = sl.tab_w;
    let close_w = layout::scale(TAB_CLOSE_W_DIP, dpi);
    let plus_left = sl.plus_left;
    let scale_f = (dpi as f32 / 96.0).max(1.0);
    let stroke = (1.15 * scale_f).max(1.0);
    let strip_hf = strip_h as f32;
    let top_margin = 4.0 * scale_f;
    let tab_r_flare = 7.0 * scale_f;
    let badge_letter: [u16; 1] = [match app {
        AppKind::Word => b'W' as u16,
        AppKind::Excel => b'X' as u16,
        AppKind::PowerPoint => b'P' as u16,
    }];

    let mut active_span: Option<(f32, f32)> = None;

    // SAFETY: balanced BeginDraw/EndDraw pair on `rt`.
    unsafe {
        rt.BeginDraw();
        rt.Clear(Some(&palette.strip_bg));

        // Clip tabs strictly inside `[tabs_left, tabs_right)` when overflowing, or allow
        // the active tab's subtle right flare when all tabs fit.
        let clip_left = if sl.overflowing {
            sl.tabs_left as f32
        } else {
            0.0
        };
        let clip_right = if sl.overflowing {
            sl.tabs_right as f32
        } else {
            (plus_left as f32 + tab_r_flare).min((strip_w - 3 * btn) as f32)
        };
        let tab_clip = rect_f(clip_left, 0.0, clip_right.max(clip_left), strip_hf);
        rt.PushAxisAlignedClip(&tab_clip, D2D1_ANTIALIAS_MODE_PER_PRIMITIVE);

        let badge_size = 15.0 * scale_f;
        let badge_left_pad = 10.0 * scale_f;
        let badge_gap = 7.0 * scale_f;
        let close_half = 3.6 * scale_f;
        let tab_cy = top_margin + (strip_hf - top_margin) * 0.5;

        // The raised (dragged) tab is painted last so it slides over its neighbours.
        let raised = raised.filter(|&r| r < titles.len());
        let order = (0..titles.len())
            .filter(|&i| Some(i) != raised)
            .chain(raised);
        for i in order {
            let title = &titles[i];
            let x0 = sl.tabs_left + (i as i32).saturating_mul(tw) - sl.scroll_x
                + slide.get(i).copied().unwrap_or(0);
            let x1 = x0.saturating_add(tw);
            if x1 <= sl.tabs_left || x0 >= sl.tabs_right {
                continue;
            }
            let x0f = x0 as f32;
            let x1f = x1 as f32;
            let is_active = active == Some(i);
            let is_detached = !is_active && detached.get(i).copied().unwrap_or(false);
            let is_tab_hover = hover == Hit::Tab(i) || hover == Hit::TabClose(i);
            let is_close_hover = hover == Hit::TabClose(i);

            if is_active {
                let align_left_border = !sl.overflowing && border_px > 0 && i == 0;
                let left_edge = if align_left_border {
                    x0.max(border_px) as f32
                } else if i == 0 && !sl.overflowing {
                    x0f
                } else {
                    x0f - tab_r_flare
                };
                if let Some(geo) = active_geo {
                    rt.FillGeometry(geo, &brushes.active_bg, None);
                }
                let span_l = left_edge.max(clip_left);
                let span_r = (x1f + tab_r_flare).min(clip_right);
                if span_r > span_l {
                    active_span = Some((span_l, span_r));
                }
            } else if is_tab_hover {
                let inset_x = 3.5 * scale_f;
                let inset_y = 4.0 * scale_f;
                let rr = D2D1_ROUNDED_RECT {
                    rect: rect_f(
                        x0f + inset_x,
                        inset_y,
                        (x1f - inset_x).max(x0f + inset_x + 1.0),
                        (strip_hf - inset_y).max(inset_y + 1.0),
                    ),
                    radiusX: 7.0 * scale_f,
                    radiusY: 7.0 * scale_f,
                };
                rt.FillRoundedRectangle(&rr, &brushes.hover_pill);
            } else if is_detached {
                let inset_x = 3.5 * scale_f;
                let inset_y = 4.0 * scale_f;
                let rr = D2D1_ROUNDED_RECT {
                    rect: rect_f(
                        x0f + inset_x,
                        inset_y,
                        (x1f - inset_x).max(x0f + inset_x + 1.0),
                        (strip_hf - inset_y).max(inset_y + 1.0),
                    ),
                    radiusX: 7.0 * scale_f,
                    radiusY: 7.0 * scale_f,
                };
                rt.FillRoundedRectangle(&rr, &brushes.detached_bg);
            }

            // Subtle vertical divider between inactive, non-hovered adjacent tabs.
            let next_hovered = hover == Hit::Tab(i + 1) || hover == Hit::TabClose(i + 1);
            if !is_active && active != Some(i + 1) && !is_tab_hover && !next_hovered {
                let div_x = x1f - 0.5;
                let inset = 9.0 * scale_f;
                rt.DrawLine(
                    pt(div_x, inset),
                    pt(div_x, (strip_hf - inset).max(inset)),
                    &brushes.divider,
                    1.0,
                    None,
                );
            }

            // App favicon badge (mini rounded square with W / X / P).
            let badge_x0 = x0f + badge_left_pad;
            let badge_y0 = tab_cy - badge_size * 0.5;
            let badge_rect = rect_f(
                badge_x0,
                badge_y0,
                badge_x0 + badge_size,
                badge_y0 + badge_size,
            );
            let badge_brush = if is_detached {
                &brushes.badge_detached
            } else {
                &brushes.accent
            };
            rt.FillRoundedRectangle(
                &D2D1_ROUNDED_RECT {
                    rect: badge_rect,
                    radiusX: 3.5 * scale_f,
                    radiusY: 3.5 * scale_f,
                },
                badge_brush,
            );
            rt.DrawText(
                &badge_letter,
                badge_format,
                &badge_rect,
                &brushes.glyph_bright,
                D2D1_DRAW_TEXT_OPTIONS_CLIP,
                DWRITE_MEASURING_MODE_NATURAL,
            );

            // Title text, clipped cleanly before the tab close button.
            let text_left = badge_x0 + badge_size + badge_gap;
            let text_right = ((x1 - close_w) as f32).max(text_left);
            title_wide_buf.clear();
            title_wide_buf.extend(title.encode_utf16());
            let (text_brush, fmt) = if is_active {
                (&brushes.text_active, active_format)
            } else if is_detached {
                (&brushes.text_detached, text_format)
            } else {
                (&brushes.text_inactive, text_format)
            };
            rt.DrawText(
                title_wide_buf,
                fmt,
                &rect_f(text_left, top_margin, text_right, strip_hf),
                text_brush,
                D2D1_DRAW_TEXT_OPTIONS_CLIP,
                DWRITE_MEASURING_MODE_NATURAL,
            );

            // Tab close `x` centered in `[x1 - close_w, x1]` with circular hover.
            let cx = (x1 - close_w) as f32 + close_w as f32 * 0.5;
            if is_close_hover {
                let r = 8.5 * scale_f;
                rt.FillEllipse(
                    &D2D1_ELLIPSE {
                        point: pt(cx, tab_cy),
                        radiusX: r,
                        radiusY: r,
                    },
                    &brushes.close_circle_hover,
                );
            }
            let close_brush = if is_detached {
                &brushes.text_detached
            } else if is_close_hover || is_active {
                &brushes.text_active
            } else {
                &brushes.glyph
            };
            draw_cross(rt, cx, tab_cy, close_half, close_brush, stroke);
        }

        if let Some(slot) = drop_indicator {
            let clamped = slot.min(titles.len());
            let ix = (sl.tabs_left + (clamped as i32).saturating_mul(tw) - sl.scroll_x) as f32;
            let bar_w = (3.0 * scale_f).max(2.0);
            let max_bx = (clip_right - bar_w).max(clip_left + 1.0);
            let bx = ix.clamp(clip_left + 1.0, max_bx);
            let bar_rr = D2D1_ROUNDED_RECT {
                rect: rect_f(
                    bx,
                    top_margin,
                    bx + bar_w,
                    (strip_hf - 4.0 * scale_f).max(top_margin + 2.0),
                ),
                radiusX: bar_w * 0.5,
                radiusY: bar_w * 0.5,
            };
            rt.FillRoundedRectangle(&bar_rr, &brushes.accent);
        }

        rt.PopAxisAlignedClip();

        // Overflow scroll chevrons `<` and `>` rendered cleanly on either side of the tab viewport.
        if sl.overflowing && sl.scroll_btn_w > 0 {
            let chev_dx = 2.4 * scale_f;
            let chev_dy = 4.2 * scale_f;
            let hover_r = 10.5 * scale_f;

            let can_left = sl.scroll_x > 0;
            let left_cx = sl.scroll_left_x as f32 + sl.scroll_btn_w as f32 * 0.5;
            if hover == Hit::ScrollLeft && can_left {
                rt.FillEllipse(
                    &D2D1_ELLIPSE {
                        point: pt(left_cx, tab_cy),
                        radiusX: hover_r,
                        radiusY: hover_r,
                    },
                    &brushes.btn_hover,
                );
            }
            let left_brush = if !can_left {
                &brushes.text_detached
            } else if hover == Hit::ScrollLeft {
                &brushes.text_active
            } else {
                &brushes.glyph
            };
            rt.DrawLine(
                pt(left_cx + chev_dx, tab_cy - chev_dy),
                pt(left_cx - chev_dx, tab_cy),
                left_brush,
                stroke,
                None,
            );
            rt.DrawLine(
                pt(left_cx - chev_dx, tab_cy),
                pt(left_cx + chev_dx, tab_cy + chev_dy),
                left_brush,
                stroke,
                None,
            );

            let can_right = sl.scroll_x < sl.max_scroll;
            let right_cx = sl.scroll_right_x as f32 + sl.scroll_btn_w as f32 * 0.5;
            if hover == Hit::ScrollRight && can_right {
                rt.FillEllipse(
                    &D2D1_ELLIPSE {
                        point: pt(right_cx, tab_cy),
                        radiusX: hover_r,
                        radiusY: hover_r,
                    },
                    &brushes.btn_hover,
                );
            }
            let right_brush = if !can_right {
                &brushes.text_detached
            } else if hover == Hit::ScrollRight {
                &brushes.text_active
            } else {
                &brushes.glyph
            };
            rt.DrawLine(
                pt(right_cx - chev_dx, tab_cy - chev_dy),
                pt(right_cx + chev_dx, tab_cy),
                right_brush,
                stroke,
                None,
            );
            rt.DrawLine(
                pt(right_cx + chev_dx, tab_cy),
                pt(right_cx - chev_dx, tab_cy + chev_dy),
                right_brush,
                stroke,
                None,
            );
        }

        // `+` button right after the last tab with Chrome circular hover highlight.
        let plus_cx = plus_left as f32 + btn as f32 * 0.5;
        let plus_cy = tab_cy;
        if hover == Hit::NewTab {
            let r = 11.5 * scale_f;
            rt.FillEllipse(
                &D2D1_ELLIPSE {
                    point: pt(plus_cx, plus_cy),
                    radiusX: r,
                    radiusY: r,
                },
                &brushes.btn_hover,
            );
        }
        let plus_half = 5.0 * scale_f;
        let plus_brush = if hover == Hit::NewTab {
            &brushes.text_active
        } else {
            &brushes.glyph
        };
        rt.DrawLine(
            pt(plus_cx - plus_half, plus_cy),
            pt(plus_cx + plus_half, plus_cy),
            plus_brush,
            stroke,
            None,
        );
        rt.DrawLine(
            pt(plus_cx, plus_cy - plus_half),
            pt(plus_cx, plus_cy + plus_half),
            plus_brush,
            stroke,
            None,
        );

        // Three window buttons on the right: Minimize, Maximize/Restore, CloseGroup.
        let min_left = strip_w - 3 * btn;
        let max_left = strip_w - 2 * btn;
        let close_left = strip_w - btn;
        let icon_half = 4.6 * scale_f;
        let btn_cy = strip_hf * 0.5;

        // Minimize
        let min_rect = rect_f(min_left as f32, 0.0, max_left as f32, strip_hf);
        let min_brush = if hover == Hit::Minimize {
            rt.FillRectangle(&min_rect, &brushes.btn_hover);
            &brushes.text_active
        } else {
            &brushes.glyph
        };
        let min_cx = min_left as f32 + btn as f32 * 0.5;
        rt.DrawLine(
            pt(min_cx - icon_half, btn_cy),
            pt(min_cx + icon_half, btn_cy),
            min_brush,
            stroke,
            None,
        );

        // Maximize / Restore
        let max_rect = rect_f(max_left as f32, 0.0, close_left as f32, strip_hf);
        let max_brush = if hover == Hit::Maximize {
            rt.FillRectangle(&max_rect, &brushes.btn_hover);
            &brushes.text_active
        } else {
            &brushes.glyph
        };
        let max_cx = max_left as f32 + btn as f32 * 0.5;
        if maximized {
            let s = icon_half * 0.85;
            let off = 2.0 * scale_f;
            // Back square (top-right offset, only top & right edges visible)
            rt.DrawLine(
                pt(max_cx - s + off, btn_cy - s - off),
                pt(max_cx + s + off, btn_cy - s - off),
                max_brush,
                stroke,
                None,
            );
            rt.DrawLine(
                pt(max_cx + s + off, btn_cy - s - off),
                pt(max_cx + s + off, btn_cy + s - off),
                max_brush,
                stroke,
                None,
            );
            // Front square
            rt.DrawRectangle(
                &rect_f(max_cx - s, btn_cy - s, max_cx + s, btn_cy + s),
                max_brush,
                stroke,
                None,
            );
        } else {
            rt.DrawRectangle(
                &rect_f(
                    max_cx - icon_half,
                    btn_cy - icon_half,
                    max_cx + icon_half,
                    btn_cy + icon_half,
                ),
                max_brush,
                stroke,
                None,
            );
        }

        // CloseGroup
        let close_rect = rect_f(close_left as f32, 0.0, strip_w as f32, strip_hf);
        let close_glyph_brush = if hover == Hit::CloseGroup {
            rt.FillRectangle(&close_rect, &brushes.close_group_red);
            &brushes.glyph_bright
        } else {
            &brushes.glyph
        };
        let close_cx = close_left as f32 + btn as f32 * 0.5;
        draw_cross(rt, close_cx, btn_cy, icon_half, close_glyph_brush, stroke);

        // Subtle bottom hairline ONLY outside the active tab so the active tab merges
        // seamlessly into Word/Excel/PowerPoint's header bar below.
        let sep_y = strip_hf - 0.5;
        match active_span {
            Some((ax0, ax1)) => {
                if ax0 > 0.5 {
                    rt.DrawLine(
                        pt(0.0, sep_y),
                        pt(ax0, sep_y),
                        &brushes.bottom_hairline,
                        1.0,
                        None,
                    );
                }
                if ax1 < strip_w as f32 - 0.5 {
                    rt.DrawLine(
                        pt(ax1, sep_y),
                        pt(strip_w as f32, sep_y),
                        &brushes.bottom_hairline,
                        1.0,
                        None,
                    );
                }
            }
            None => {
                rt.DrawLine(
                    pt(0.0, sep_y),
                    pt(strip_w as f32, sep_y),
                    &brushes.bottom_hairline,
                    1.0,
                    None,
                );
            }
        }

        rt.EndDraw(None, None)
    }
}

impl Drop for TabStripRenderer {
    fn drop(&mut self) {
        // SAFETY: freeing the two cached GDI solid brushes owned by this renderer.
        unsafe {
            if !self.gdi_border_brush.is_invalid() {
                let _ = DeleteObject(self.gdi_border_brush.into());
            }
            if !self.gdi_demo_bg_brush.is_invalid() {
                let _ = DeleteObject(self.gdi_demo_bg_brush.into());
            }
        }
    }
}

fn draw_cross(
    rt: &ID2D1DCRenderTarget,
    cx: f32,
    cy: f32,
    half: f32,
    brush: &ID2D1SolidColorBrush,
    stroke: f32,
) {
    // SAFETY: called inside an active BeginDraw/EndDraw pair on `rt`.
    unsafe {
        rt.DrawLine(
            pt(cx - half, cy - half),
            pt(cx + half, cy + half),
            brush,
            stroke,
            None,
        );
        rt.DrawLine(
            pt(cx + half, cy - half),
            pt(cx - half, cy + half),
            brush,
            stroke,
            None,
        );
    }
}

fn accent_color(app: AppKind) -> D2D1_COLOR_F {
    match app {
        AppKind::Word => rgb(0x2B, 0x7C, 0xD3),
        AppKind::Excel => rgb(0x1D, 0x8A, 0x4E),
        AppKind::PowerPoint => rgb(0xD2, 0x47, 0x26),
    }
}

fn rgb(r: u8, g: u8, b: u8) -> D2D1_COLOR_F {
    D2D1_COLOR_F {
        r: r as f32 / 255.0,
        g: g as f32 / 255.0,
        b: b as f32 / 255.0,
        a: 1.0,
    }
}

fn rect_f(left: f32, top: f32, right: f32, bottom: f32) -> D2D_RECT_F {
    D2D_RECT_F {
        left,
        top,
        right,
        bottom,
    }
}

fn pt(x: f32, y: f32) -> Vector2 {
    Vector2 { X: x, Y: y }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn each_office_app_has_a_distinct_accent_color() {
        let w = accent_color(AppKind::Word);
        let e = accent_color(AppKind::Excel);
        let p = accent_color(AppKind::PowerPoint);
        assert_ne!(w, e);
        assert_ne!(e, p);
        assert_ne!(w, p);
    }

    #[test]
    fn maps_office_and_windows_theme_registry_values() {
        assert_eq!(
            theme_from_registry_values(Some(3), Some(1)),
            ThemeMode::DarkGray
        );
        assert_eq!(
            theme_from_registry_values(Some(4), Some(1)),
            ThemeMode::DarkBlack
        );
        assert_eq!(
            theme_from_registry_values(Some(0), Some(0)),
            ThemeMode::Light
        );
        assert_eq!(
            theme_from_registry_values(Some(5), Some(0)),
            ThemeMode::Light
        );
        // 6 = Use system setting
        assert_eq!(
            theme_from_registry_values(Some(6), Some(0)),
            ThemeMode::DarkGray
        );
        assert_eq!(
            theme_from_registry_values(Some(6), Some(1)),
            ThemeMode::Light
        );
        assert_eq!(
            theme_from_registry_values(None, Some(0)),
            ThemeMode::DarkGray
        );
        assert_eq!(theme_from_registry_values(None, Some(1)), ThemeMode::Light);
    }

    #[test]
    fn shared_factories_are_reused_across_renderers_and_released_on_drop() {
        let r1 = TabStripRenderer::new(AppKind::Word).expect("word renderer");
        let r2 = TabStripRenderer::new(AppKind::Excel).expect("excel renderer");
        assert!(Rc::ptr_eq(&r1.factories, &r2.factories));
        drop(r1);
        assert!(SHARED_FACTORIES.with(|slot| slot.borrow().upgrade().is_some()));
        drop(r2);
        assert!(SHARED_FACTORIES.with(|slot| slot.borrow().upgrade().is_none()));
    }
}
