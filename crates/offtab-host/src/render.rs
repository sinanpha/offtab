use offtab_core::app::AppKind;
use offtab_core::layout::{self, Hit, BUTTON_W_DIP, STRIP_HEIGHT_DIP, TAB_CLOSE_W_DIP};
use windows::core::w;
use windows::Win32::Foundation::{COLORREF, D2DERR_RECREATE_TARGET, RECT};
use windows::Win32::Graphics::Direct2D::Common::{
    D2D1_ALPHA_MODE_IGNORE, D2D1_COLOR_F, D2D1_PIXEL_FORMAT, D2D_RECT_F,
};
use windows::Win32::Graphics::Direct2D::{
    D2D1CreateFactory, ID2D1DCRenderTarget, ID2D1Factory, ID2D1SolidColorBrush,
    D2D1_ANTIALIAS_MODE_PER_PRIMITIVE, D2D1_DRAW_TEXT_OPTIONS_CLIP,
    D2D1_FACTORY_TYPE_SINGLE_THREADED, D2D1_RENDER_TARGET_PROPERTIES,
    D2D1_RENDER_TARGET_TYPE_DEFAULT, D2D1_RENDER_TARGET_USAGE_NONE,
};
use windows::Win32::Graphics::DirectWrite::{
    DWriteCreateFactory, IDWriteFactory, IDWriteTextFormat, DWRITE_FACTORY_TYPE_SHARED,
    DWRITE_FONT_STRETCH_NORMAL, DWRITE_FONT_STYLE_NORMAL, DWRITE_FONT_WEIGHT_NORMAL,
    DWRITE_MEASURING_MODE_NATURAL, DWRITE_PARAGRAPH_ALIGNMENT_CENTER,
    DWRITE_TEXT_ALIGNMENT_LEADING, DWRITE_TRIMMING, DWRITE_TRIMMING_GRANULARITY_CHARACTER,
    DWRITE_WORD_WRAPPING_NO_WRAP,
};
use windows::Win32::Graphics::Dxgi::Common::DXGI_FORMAT_B8G8R8A8_UNORM;
use windows::Win32::Graphics::Gdi::{
    BitBlt, CreateCompatibleBitmap, CreateCompatibleDC, CreateSolidBrush, DeleteDC, DeleteObject,
    FillRect, SelectObject, HBITMAP, HBRUSH, HDC, HGDIOBJ, SRCCOPY,
};
use windows_numerics::Vector2;

struct Brushes {
    strip_bg: ID2D1SolidColorBrush,
    active_bg: ID2D1SolidColorBrush,
    detached_bg: ID2D1SolidColorBrush,
    hover_bg: ID2D1SolidColorBrush,
    close_pill: ID2D1SolidColorBrush,
    close_red: ID2D1SolidColorBrush,
    accent: ID2D1SolidColorBrush,
    divider: ID2D1SolidColorBrush,
    text_active: ID2D1SolidColorBrush,
    text_inactive: ID2D1SolidColorBrush,
    text_detached: ID2D1SolidColorBrush,
    glyph: ID2D1SolidColorBrush,
    white: ID2D1SolidColorBrush,
    border: ID2D1SolidColorBrush,
}

impl Brushes {
    fn new(rt: &ID2D1DCRenderTarget, app: AppKind) -> windows::core::Result<Self> {
        // SAFETY: creating solid color brushes on the live DC render target.
        unsafe {
            Ok(Self {
                strip_bg: rt.CreateSolidColorBrush(&rgb(0xE8, 0xEA, 0xED), None)?,
                active_bg: rt.CreateSolidColorBrush(&rgb(0xFF, 0xFF, 0xFF), None)?,
                detached_bg: rt.CreateSolidColorBrush(&rgb(0xE2, 0xE4, 0xE8), None)?,
                hover_bg: rt.CreateSolidColorBrush(&rgb(0xDC, 0xE0, 0xE5), None)?,
                close_pill: rt.CreateSolidColorBrush(&rgb(0xC8, 0xCE, 0xD6), None)?,
                close_red: rt.CreateSolidColorBrush(&rgb(0xE8, 0x11, 0x23), None)?,
                accent: rt.CreateSolidColorBrush(&accent_color(app), None)?,
                divider: rt.CreateSolidColorBrush(&rgb(0xC8, 0xCD, 0xD3), None)?,
                text_active: rt.CreateSolidColorBrush(&rgb(0x1F, 0x1F, 0x1F), None)?,
                text_inactive: rt.CreateSolidColorBrush(&rgb(0x4A, 0x4F, 0x55), None)?,
                text_detached: rt.CreateSolidColorBrush(&rgb(0x9A, 0xA0, 0xA6), None)?,
                glyph: rt.CreateSolidColorBrush(&rgb(0x4A, 0x4F, 0x55), None)?,
                white: rt.CreateSolidColorBrush(&rgb(0xFF, 0xFF, 0xFF), None)?,
                border: rt.CreateSolidColorBrush(&rgb(0xD0, 0xD4, 0xDA), None)?,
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

/// Direct2D + DirectWrite renderer for one application's tab strip.
///
/// Renders strictly to a strip-sized `(strip_w × strip_h)` backbuffer via `ID2D1DCRenderTarget`
/// so a full-screen frame never allocates a full-screen GPU swapchain or stalls on VSync.
pub struct TabStripRenderer {
    app: AppKind,
    d2d: ID2D1Factory,
    dwrite: IDWriteFactory,
    target: Option<ID2D1DCRenderTarget>,
    brushes: Option<Brushes>,
    backbuffer: Option<StripBackbuffer>,
    gdi_border_brush: HBRUSH,
    gdi_demo_bg_brush: HBRUSH,
    text_format: Option<IDWriteTextFormat>,
    text_format_dpi: u32,
    hover: Hit,
    detached: Vec<bool>,
}

impl TabStripRenderer {
    pub fn new(app: AppKind) -> windows::core::Result<Self> {
        // SAFETY: creating independent COM factories on the UI thread.
        let d2d: ID2D1Factory =
            unsafe { D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, None)? };
        // SAFETY: shared DirectWrite factory creation is thread-safe.
        let dwrite: IDWriteFactory = unsafe { DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED)? };
        // SAFETY: creating two small cached GDI solid brushes (BGR format).
        let gdi_border_brush = unsafe { CreateSolidBrush(COLORREF(0x00DA_D4D0)) };
        let gdi_demo_bg_brush = unsafe { CreateSolidBrush(COLORREF(0x00F3_F3F3)) };
        Ok(Self {
            app,
            d2d,
            dwrite,
            target: None,
            brushes: None,
            backbuffer: None,
            gdi_border_brush,
            gdi_demo_bg_brush,
            text_format: None,
            text_format_dpi: 0,
            hover: Hit::Nothing,
            detached: Vec::new(),
        })
    }

    pub fn set_hover(&mut self, hit: Hit) {
        self.hover = hit;
    }

    pub fn set_detached(&mut self, detached: &[bool]) {
        self.detached.clear();
        self.detached.extend_from_slice(detached);
    }

    #[allow(clippy::too_many_arguments)]
    pub fn draw(
        &mut self,
        hdc: HDC,
        titles: &[String],
        active: Option<usize>,
        dpi: u32,
        size: (i32, i32),
        border_px: i32,
        hollow_body: bool,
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
        if self.ensure_text_format(dpi).is_err() {
            return;
        }
        let Some(mem_dc) = StripBackbuffer::ensure(&mut self.backbuffer, hdc, strip_w, strip_h)
        else {
            return;
        };

        let Some(rt) = self.target.clone() else {
            return;
        };
        let Some(brushes) = self.brushes.as_ref() else {
            return;
        };
        let Some(text_format) = self.text_format.clone() else {
            return;
        };

        let bind_rect = RECT {
            left: 0,
            top: 0,
            right: strip_w,
            bottom: strip_h,
        };
        // SAFETY: binding DC render target to the valid strip-sized memory DC.
        if unsafe { rt.BindDC(mem_dc, &bind_rect) }.is_err() {
            return;
        }

        let result = self.paint_strip(
            &rt,
            brushes,
            &text_format,
            titles,
            active,
            dpi,
            strip_w,
            strip_h,
        );
        match result {
            Ok(()) => {
                // SAFETY: blitting the freshly rendered strip from memory DC to window paint DC.
                let _ = unsafe { BitBlt(hdc, 0, 0, strip_w, strip_h, Some(mem_dc), 0, 0, SRCCOPY) };
            }
            Err(e) if e.code() == D2DERR_RECREATE_TARGET => {
                self.brushes = None;
                self.target = None;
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
        if self.target.is_some() && self.brushes.is_some() {
            return Ok(());
        }
        let props = D2D1_RENDER_TARGET_PROPERTIES {
            r#type: D2D1_RENDER_TARGET_TYPE_DEFAULT,
            pixelFormat: D2D1_PIXEL_FORMAT {
                format: DXGI_FORMAT_B8G8R8A8_UNORM,
                alphaMode: D2D1_ALPHA_MODE_IGNORE,
            },
            dpiX: 96.0,
            dpiY: 96.0,
            usage: D2D1_RENDER_TARGET_USAGE_NONE,
            ..Default::default()
        };
        // SAFETY: creating a lightweight DC render target on the UI thread.
        let rt = unsafe { self.d2d.CreateDCRenderTarget(&props)? };
        let brushes = Brushes::new(&rt, self.app)?;
        self.target = Some(rt);
        self.brushes = Some(brushes);
        Ok(())
    }

    fn ensure_text_format(&mut self, dpi: u32) -> windows::core::Result<()> {
        if self.text_format.is_some() && self.text_format_dpi == dpi {
            return Ok(());
        }
        let font_px = 12.5_f32 * (dpi as f32 / 96.0);
        // SAFETY: valid DirectWrite factory and null-terminated static wide strings.
        let fmt = unsafe {
            self.dwrite.CreateTextFormat(
                w!("Segoe UI"),
                None,
                DWRITE_FONT_WEIGHT_NORMAL,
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
            let sign = self.dwrite.CreateEllipsisTrimmingSign(&fmt)?;
            let trimming = DWRITE_TRIMMING {
                granularity: DWRITE_TRIMMING_GRANULARITY_CHARACTER,
                delimiter: 0,
                delimiterCount: 0,
            };
            fmt.SetTrimming(&trimming, Some(&sign))?;
        }
        self.text_format = Some(fmt);
        self.text_format_dpi = dpi;
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    fn paint_strip(
        &self,
        rt: &ID2D1DCRenderTarget,
        brushes: &Brushes,
        text_format: &IDWriteTextFormat,
        titles: &[String],
        active: Option<usize>,
        dpi: u32,
        strip_w: i32,
        strip_h: i32,
    ) -> windows::core::Result<()> {
        let btn = layout::scale(BUTTON_W_DIP, dpi);
        let tw = layout::tab_width(strip_w, titles.len(), dpi);
        let close_w = layout::scale(TAB_CLOSE_W_DIP, dpi);
        let n = i32::try_from(titles.len()).unwrap_or(i32::MAX);
        let tabs_end = tw.saturating_mul(n);
        let plus_left = tabs_end.min(strip_w - 4 * btn).max(0);
        let scale_f = (dpi as f32 / 96.0).max(1.0);
        let stroke = (1.25 * scale_f).max(1.0);

        // SAFETY: balanced BeginDraw/EndDraw pair on `rt`.
        unsafe {
            rt.BeginDraw();
            rt.Clear(Some(&rgb(0xE8, 0xEA, 0xED)));

            // Tabs clipped strictly before `+` and window buttons (matches `layout::hit_test`).
            let tab_clip = rect_f(0.0, 0.0, plus_left as f32, strip_h as f32);
            rt.PushAxisAlignedClip(&tab_clip, D2D1_ANTIALIAS_MODE_PER_PRIMITIVE);

            let text_pad = layout::scale(10, dpi) as f32;
            let accent_h = (2.0 * scale_f).round().max(2.0);
            let close_half = 4.0 * scale_f;

            for (i, title) in titles.iter().enumerate() {
                let x0 = (i as i32).saturating_mul(tw);
                if x0 >= plus_left {
                    break;
                }
                let x1 = x0.saturating_add(tw);
                let is_active = active == Some(i);
                let is_detached = !is_active && self.detached.get(i).copied().unwrap_or(false);
                let is_tab_hover = self.hover == Hit::Tab(i) || self.hover == Hit::TabClose(i);
                let is_close_hover = self.hover == Hit::TabClose(i);

                let tab_rect = rect_f(x0 as f32, 0.0, x1 as f32, strip_h as f32);
                if is_active {
                    rt.FillRectangle(&tab_rect, &brushes.active_bg);
                    rt.FillRectangle(
                        &rect_f(x0 as f32, 0.0, x1 as f32, accent_h),
                        &brushes.accent,
                    );
                } else if is_tab_hover {
                    rt.FillRectangle(&tab_rect, &brushes.hover_bg);
                } else if is_detached {
                    rt.FillRectangle(&tab_rect, &brushes.detached_bg);
                }

                // Right divider between non-active adjacent tabs.
                if !is_active && active != Some(i + 1) {
                    let div_x = (x1 as f32) - 0.5;
                    let inset = 7.0 * scale_f;
                    rt.DrawLine(
                        pt(div_x, inset),
                        pt(div_x, (strip_h as f32 - inset).max(inset)),
                        &brushes.divider,
                        1.0,
                        None,
                    );
                }

                // Title text, clipped before the tab close button.
                let text_left = x0 as f32 + text_pad;
                let text_right = ((x1 - close_w) as f32).max(text_left);
                let wide: Vec<u16> = title.encode_utf16().collect();
                let text_brush = if is_active {
                    &brushes.text_active
                } else if is_detached {
                    &brushes.text_detached
                } else {
                    &brushes.text_inactive
                };
                rt.DrawText(
                    &wide,
                    text_format,
                    &rect_f(text_left, 0.0, text_right, strip_h as f32),
                    text_brush,
                    D2D1_DRAW_TEXT_OPTIONS_CLIP,
                    DWRITE_MEASURING_MODE_NATURAL,
                );

                // Tab close `x` centered in `[x1 - close_w, x1]`.
                let cx = (x1 - close_w) as f32 + close_w as f32 * 0.5;
                let cy = strip_h as f32 * 0.5;
                if is_close_hover {
                    let pill = 9.0 * scale_f;
                    rt.FillRectangle(
                        &rect_f(cx - pill, cy - pill, cx + pill, cy + pill),
                        &brushes.close_pill,
                    );
                }
                let close_brush = if is_detached {
                    &brushes.text_detached
                } else {
                    &brushes.glyph
                };
                draw_cross(rt, cx, cy, close_half, close_brush, stroke);
            }

            rt.PopAxisAlignedClip();

            // `+` button right after the last tab, clamped before window buttons.
            let plus_rect = rect_f(
                plus_left as f32,
                0.0,
                (plus_left + btn) as f32,
                strip_h as f32,
            );
            if self.hover == Hit::NewTab {
                rt.FillRectangle(&plus_rect, &brushes.hover_bg);
            }
            let plus_cx = plus_left as f32 + btn as f32 * 0.5;
            let plus_cy = strip_h as f32 * 0.5;
            let plus_half = 5.0 * scale_f;
            rt.DrawLine(
                pt(plus_cx - plus_half, plus_cy),
                pt(plus_cx + plus_half, plus_cy),
                &brushes.glyph,
                stroke,
                None,
            );
            rt.DrawLine(
                pt(plus_cx, plus_cy - plus_half),
                pt(plus_cx, plus_cy + plus_half),
                &brushes.glyph,
                stroke,
                None,
            );

            // Three window buttons on the right: Minimize, Maximize, CloseGroup.
            let min_left = strip_w - 3 * btn;
            let max_left = strip_w - 2 * btn;
            let close_left = strip_w - btn;
            let icon_half = 5.0 * scale_f;
            let btn_cy = strip_h as f32 * 0.5;

            // Minimize
            let min_rect = rect_f(min_left as f32, 0.0, max_left as f32, strip_h as f32);
            if self.hover == Hit::Minimize {
                rt.FillRectangle(&min_rect, &brushes.hover_bg);
            }
            let min_cx = min_left as f32 + btn as f32 * 0.5;
            rt.DrawLine(
                pt(min_cx - icon_half, btn_cy),
                pt(min_cx + icon_half, btn_cy),
                &brushes.glyph,
                stroke,
                None,
            );

            // Maximize
            let max_rect = rect_f(max_left as f32, 0.0, close_left as f32, strip_h as f32);
            if self.hover == Hit::Maximize {
                rt.FillRectangle(&max_rect, &brushes.hover_bg);
            }
            let max_cx = max_left as f32 + btn as f32 * 0.5;
            rt.DrawRectangle(
                &rect_f(
                    max_cx - icon_half,
                    btn_cy - icon_half,
                    max_cx + icon_half,
                    btn_cy + icon_half,
                ),
                &brushes.glyph,
                stroke,
                None,
            );

            // CloseGroup
            let close_rect = rect_f(close_left as f32, 0.0, strip_w as f32, strip_h as f32);
            let close_glyph_brush = if self.hover == Hit::CloseGroup {
                rt.FillRectangle(&close_rect, &brushes.close_red);
                &brushes.white
            } else {
                &brushes.glyph
            };
            let close_cx = close_left as f32 + btn as f32 * 0.5;
            draw_cross(rt, close_cx, btn_cy, icon_half, close_glyph_brush, stroke);

            // Bottom strip separator.
            let sep_y = (strip_h as f32) - 0.5;
            rt.DrawLine(
                pt(0.0, sep_y),
                pt(strip_w as f32, sep_y),
                &brushes.border,
                1.0,
                None,
            );

            let _ = &brushes.strip_bg;
            rt.EndDraw(None, None)
        }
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
        AppKind::Word => rgb(0x18, 0x5A, 0xBD),
        AppKind::Excel => rgb(0x10, 0x7C, 0x41),
        AppKind::PowerPoint => rgb(0xC4, 0x3E, 0x1C),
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
}
