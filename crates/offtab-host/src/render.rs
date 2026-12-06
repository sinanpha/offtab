use offtab_core::app::AppKind;
use offtab_core::layout::{self, Hit, BUTTON_W_DIP, STRIP_HEIGHT_DIP, TAB_CLOSE_W_DIP};
use windows::core::w;
use windows::Win32::Foundation::{D2DERR_RECREATE_TARGET, HWND};
use windows::Win32::Graphics::Direct2D::Common::{D2D1_COLOR_F, D2D_RECT_F, D2D_SIZE_U};
use windows::Win32::Graphics::Direct2D::{
    D2D1CreateFactory, ID2D1Factory, ID2D1HwndRenderTarget, ID2D1SolidColorBrush,
    D2D1_ANTIALIAS_MODE_PER_PRIMITIVE, D2D1_DRAW_TEXT_OPTIONS_CLIP,
    D2D1_FACTORY_TYPE_SINGLE_THREADED, D2D1_HWND_RENDER_TARGET_PROPERTIES,
    D2D1_PRESENT_OPTIONS_NONE, D2D1_RENDER_TARGET_PROPERTIES,
};
use windows::Win32::Graphics::DirectWrite::{
    DWriteCreateFactory, IDWriteFactory, IDWriteTextFormat, DWRITE_FACTORY_TYPE_SHARED,
    DWRITE_FONT_STRETCH_NORMAL, DWRITE_FONT_STYLE_NORMAL, DWRITE_FONT_WEIGHT_NORMAL,
    DWRITE_MEASURING_MODE_NATURAL, DWRITE_PARAGRAPH_ALIGNMENT_CENTER,
    DWRITE_TEXT_ALIGNMENT_LEADING, DWRITE_TRIMMING, DWRITE_TRIMMING_GRANULARITY_CHARACTER,
    DWRITE_WORD_WRAPPING_NO_WRAP,
};
use windows_numerics::Vector2;

/// Direct2D + DirectWrite renderer for one application's tab strip.
///
/// The render target's DPI is locked to 96.0 so 1 D2D unit equals 1 physical pixel,
/// matching `offtab_core::layout` coordinates 1:1 with zero rounding drift. Font sizes
/// and stroke widths are scaled explicitly by `dpi`.
pub struct TabStripRenderer {
    hwnd: HWND,
    app: AppKind,
    d2d: ID2D1Factory,
    dwrite: IDWriteFactory,
    target: Option<ID2D1HwndRenderTarget>,
    target_size: (u32, u32),
    text_format: Option<IDWriteTextFormat>,
    text_format_dpi: u32,
    hover: Hit,
    detached: Vec<bool>,
}

impl TabStripRenderer {
    pub fn new(hwnd: HWND, app: AppKind) -> windows::core::Result<Self> {
        // SAFETY: creating independent COM factories on the UI thread.
        let d2d: ID2D1Factory =
            unsafe { D2D1CreateFactory(D2D1_FACTORY_TYPE_SINGLE_THREADED, None)? };
        // SAFETY: shared DirectWrite factory creation is thread-safe.
        let dwrite: IDWriteFactory = unsafe { DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED)? };
        Ok(Self {
            hwnd,
            app,
            d2d,
            dwrite,
            target: None,
            target_size: (0, 0),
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

    pub fn draw(&mut self, titles: &[String], active: Option<usize>, dpi: u32, size: (i32, i32)) {
        if size.0 <= 0 || size.1 <= 0 {
            return;
        }
        let dpi = dpi.max(1);
        if self.ensure_target(size.0 as u32, size.1 as u32).is_err() {
            return;
        }
        if self.ensure_text_format(dpi).is_err() {
            return;
        }

        let Some(rt) = self.target.clone() else {
            return;
        };
        let Some(text_format) = self.text_format.clone() else {
            return;
        };

        let result = self.paint(&rt, &text_format, titles, active, dpi, size);
        if let Err(e) = result {
            if e.code() == D2DERR_RECREATE_TARGET {
                self.target = None;
                self.target_size = (0, 0);
            }
        }
    }

    fn ensure_target(&mut self, w: u32, h: u32) -> windows::core::Result<()> {
        if let Some(rt) = &self.target {
            if self.target_size != (w, h) {
                // SAFETY: valid render target resized to the window's current client pixel size.
                unsafe {
                    rt.Resize(&D2D_SIZE_U {
                        width: w,
                        height: h,
                    })?
                };
                self.target_size = (w, h);
            }
            return Ok(());
        }

        let rt_props = D2D1_RENDER_TARGET_PROPERTIES::default();
        let hwnd_props = D2D1_HWND_RENDER_TARGET_PROPERTIES {
            hwnd: self.hwnd,
            pixelSize: D2D_SIZE_U {
                width: w,
                height: h,
            },
            presentOptions: D2D1_PRESENT_OPTIONS_NONE,
        };
        // SAFETY: `self.hwnd` is owned by the live `Frame` that owns this renderer.
        let rt = unsafe { self.d2d.CreateHwndRenderTarget(&rt_props, &hwnd_props)? };
        // SAFETY: locking D2D DPI to 96 makes coordinates 1:1 with physical pixels from `layout`.
        unsafe { rt.SetDpi(96.0, 96.0) };
        self.target = Some(rt);
        self.target_size = (w, h);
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

    fn paint(
        &self,
        rt: &ID2D1HwndRenderTarget,
        text_format: &IDWriteTextFormat,
        titles: &[String],
        active: Option<usize>,
        dpi: u32,
        size: (i32, i32),
    ) -> windows::core::Result<()> {
        let (strip_w, total_h) = size;
        let strip_h = layout::scale(STRIP_HEIGHT_DIP, dpi);
        let btn = layout::scale(BUTTON_W_DIP, dpi);
        let tw = layout::tab_width(strip_w, titles.len(), dpi);
        let close_w = layout::scale(TAB_CLOSE_W_DIP, dpi);
        let n = i32::try_from(titles.len()).unwrap_or(i32::MAX);
        let tabs_end = tw.saturating_mul(n);
        let plus_left = tabs_end.min(strip_w - 4 * btn).max(0);
        let scale_f = (dpi as f32 / 96.0).max(1.0);
        let stroke = (1.25 * scale_f).max(1.0);

        // SAFETY: creating temporary brushes on the active render target for this frame.
        let brush_strip_bg = unsafe { rt.CreateSolidColorBrush(&rgb(0xE8, 0xEA, 0xED), None)? };
        let brush_active_bg = unsafe { rt.CreateSolidColorBrush(&rgb(0xFF, 0xFF, 0xFF), None)? };
        let brush_detached_bg = unsafe { rt.CreateSolidColorBrush(&rgb(0xE2, 0xE4, 0xE8), None)? };
        let brush_hover_bg = unsafe { rt.CreateSolidColorBrush(&rgb(0xDC, 0xE0, 0xE5), None)? };
        let brush_close_pill = unsafe { rt.CreateSolidColorBrush(&rgb(0xC8, 0xCE, 0xD6), None)? };
        let brush_close_red = unsafe { rt.CreateSolidColorBrush(&rgb(0xE8, 0x11, 0x23), None)? };
        let brush_accent = unsafe { rt.CreateSolidColorBrush(&accent_color(self.app), None)? };
        let brush_divider = unsafe { rt.CreateSolidColorBrush(&rgb(0xC8, 0xCD, 0xD3), None)? };
        let brush_text_active = unsafe { rt.CreateSolidColorBrush(&rgb(0x1F, 0x1F, 0x1F), None)? };
        let brush_text_inactive =
            unsafe { rt.CreateSolidColorBrush(&rgb(0x4A, 0x4F, 0x55), None)? };
        let brush_text_detached =
            unsafe { rt.CreateSolidColorBrush(&rgb(0x9A, 0xA0, 0xA6), None)? };
        let brush_glyph = unsafe { rt.CreateSolidColorBrush(&rgb(0x4A, 0x4F, 0x55), None)? };
        let brush_white = unsafe { rt.CreateSolidColorBrush(&rgb(0xFF, 0xFF, 0xFF), None)? };
        let brush_border = unsafe { rt.CreateSolidColorBrush(&rgb(0xD0, 0xD4, 0xDA), None)? };

        // SAFETY: balanced BeginDraw/EndDraw pair on `rt`.
        unsafe {
            rt.BeginDraw();
            rt.Clear(Some(&rgb(0xF3, 0xF3, 0xF3)));

            // Tab strip background.
            rt.FillRectangle(
                &rect_f(0.0, 0.0, strip_w as f32, strip_h as f32),
                &brush_strip_bg,
            );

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
                    rt.FillRectangle(&tab_rect, &brush_active_bg);
                    rt.FillRectangle(&rect_f(x0 as f32, 0.0, x1 as f32, accent_h), &brush_accent);
                } else if is_tab_hover {
                    rt.FillRectangle(&tab_rect, &brush_hover_bg);
                } else if is_detached {
                    rt.FillRectangle(&tab_rect, &brush_detached_bg);
                }

                // Right divider between non-active adjacent tabs.
                if !is_active && active != Some(i + 1) {
                    let div_x = (x1 as f32) - 0.5;
                    let inset = 7.0 * scale_f;
                    rt.DrawLine(
                        pt(div_x, inset),
                        pt(div_x, (strip_h as f32 - inset).max(inset)),
                        &brush_divider,
                        1.0,
                        None,
                    );
                }

                // Title text, clipped before the tab close button.
                let text_left = x0 as f32 + text_pad;
                let text_right = ((x1 - close_w) as f32).max(text_left);
                let wide: Vec<u16> = title.encode_utf16().collect();
                let text_brush = if is_active {
                    &brush_text_active
                } else if is_detached {
                    &brush_text_detached
                } else {
                    &brush_text_inactive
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
                        &brush_close_pill,
                    );
                }
                let close_brush = if is_detached {
                    &brush_text_detached
                } else {
                    &brush_glyph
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
                rt.FillRectangle(&plus_rect, &brush_hover_bg);
            }
            let plus_cx = plus_left as f32 + btn as f32 * 0.5;
            let plus_cy = strip_h as f32 * 0.5;
            let plus_half = 5.0 * scale_f;
            rt.DrawLine(
                pt(plus_cx - plus_half, plus_cy),
                pt(plus_cx + plus_half, plus_cy),
                &brush_glyph,
                stroke,
                None,
            );
            rt.DrawLine(
                pt(plus_cx, plus_cy - plus_half),
                pt(plus_cx, plus_cy + plus_half),
                &brush_glyph,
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
                rt.FillRectangle(&min_rect, &brush_hover_bg);
            }
            let min_cx = min_left as f32 + btn as f32 * 0.5;
            rt.DrawLine(
                pt(min_cx - icon_half, btn_cy),
                pt(min_cx + icon_half, btn_cy),
                &brush_glyph,
                stroke,
                None,
            );

            // Maximize
            let max_rect = rect_f(max_left as f32, 0.0, close_left as f32, strip_h as f32);
            if self.hover == Hit::Maximize {
                rt.FillRectangle(&max_rect, &brush_hover_bg);
            }
            let max_cx = max_left as f32 + btn as f32 * 0.5;
            rt.DrawRectangle(
                &rect_f(
                    max_cx - icon_half,
                    btn_cy - icon_half,
                    max_cx + icon_half,
                    btn_cy + icon_half,
                ),
                &brush_glyph,
                stroke,
                None,
            );

            // CloseGroup
            let close_rect = rect_f(close_left as f32, 0.0, strip_w as f32, strip_h as f32);
            let close_glyph_brush = if self.hover == Hit::CloseGroup {
                rt.FillRectangle(&close_rect, &brush_close_red);
                &brush_white
            } else {
                &brush_glyph
            };
            let close_cx = close_left as f32 + btn as f32 * 0.5;
            draw_cross(rt, close_cx, btn_cy, icon_half, close_glyph_brush, stroke);

            // Bottom strip separator.
            let sep_y = (strip_h as f32) - 0.5;
            rt.DrawLine(
                pt(0.0, sep_y),
                pt(strip_w as f32, sep_y),
                &brush_border,
                1.0,
                None,
            );

            // Subtle outer border when body area is visible (e.g. `--demo`).
            if total_h > strip_h {
                rt.DrawRectangle(
                    &rect_f(0.5, 0.5, strip_w as f32 - 0.5, total_h as f32 - 0.5),
                    &brush_border,
                    1.0,
                    None,
                );
            }

            rt.EndDraw(None, None)
        }
    }
}

fn draw_cross(
    rt: &ID2D1HwndRenderTarget,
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
