//! Vẽ bằng tiny-skia lên một DIB 32-bit rồi `BitBlt` vào cửa sổ (giữ alpha cho Mica).
//! Chép và rút gọn từ WinDock `src/gfx.rs`.

use tiny_skia::{
    FillRule, Paint, Path, PathBuilder, Pixmap, PixmapMut, PixmapPaint, Rect, Stroke, Transform,
};
use windows::Win32::Foundation::HWND;
use windows::Win32::Graphics::Dwm::{
    DwmExtendFrameIntoClientArea, DwmSetWindowAttribute, DWMSBT_MAINWINDOW, DWMSBT_TABBEDWINDOW,
    DWMWA_SYSTEMBACKDROP_TYPE, DWMWA_USE_IMMERSIVE_DARK_MODE, DWMWA_WINDOW_CORNER_PREFERENCE,
    DWMWCP_ROUND, DWM_SYSTEMBACKDROP_TYPE,
};
use windows::Win32::Graphics::Gdi::{
    BitBlt, CreateCompatibleDC, CreateDIBSection, DeleteDC, DeleteObject, GetDC, ReleaseDC,
    SelectObject, BITMAPINFO, BITMAPINFOHEADER, BI_RGB, DIB_RGB_COLORS, HBITMAP, HDC, HGDIOBJ,
    SRCCOPY,
};
use windows::Win32::UI::Controls::MARGINS;

pub use crate::ui::text::FontFace;

/// Màu RGBA thẳng (chưa nhân alpha).
pub type Rgba = [u8; 4];

// ---------------------------------------------------------------- chữ

pub fn text_width(face: FontFace, size: f32, text: &str) -> f32 {
    crate::ui::text::text_width(face, size, text)
}

/// Cắt `text` kèm dấu "…" cho vừa `max_w` px (tìm nhị phân).
pub fn fit_text(face: FontFace, size: f32, text: &str, max_w: f32) -> String {
    if max_w <= 0.0 {
        return String::new();
    }
    if text_width(face, size, text) <= max_w {
        return text.to_string();
    }
    let chars: Vec<char> = text.chars().collect();
    let (mut lo, mut hi) = (0usize, chars.len());
    let mut best = String::new();
    while lo < hi {
        let mid = (lo + hi).div_ceil(2);
        let cand = chars[..mid]
            .iter()
            .collect::<String>()
            .trim_end()
            .to_string()
            + "…";
        if text_width(face, size, &cand) <= max_w {
            best = cand;
            lo = mid;
        } else {
            hi = mid - 1;
        }
    }
    best
}

/// Ngắt dòng theo từ cho vừa `max_w`; quá `max_lines` thì dòng cuối bị cắt kèm "…".
pub fn wrap_text(
    face: FontFace,
    size: f32,
    text: &str,
    max_w: f32,
    max_lines: usize,
) -> Vec<String> {
    let mut lines: Vec<String> = Vec::new();
    let mut cur = String::new();
    for word in text.split_whitespace() {
        let cand = if cur.is_empty() {
            word.to_string()
        } else {
            format!("{cur} {word}")
        };
        if cur.is_empty() || text_width(face, size, &cand) <= max_w {
            cur = cand;
        } else {
            lines.push(std::mem::take(&mut cur));
            cur = word.to_string();
        }
    }
    if !cur.is_empty() {
        lines.push(cur);
    }
    if lines.len() > max_lines {
        let rest = lines[max_lines - 1..].join(" ");
        lines.truncate(max_lines - 1);
        lines.push(rest);
    }
    lines
        .into_iter()
        .map(|l| fit_text(face, size, &l, max_w))
        .collect()
}

/// Vẽ chữ với đường cơ sở ở `baseline`; trả về x sau ký tự cuối.
pub fn draw_text(
    pm: &mut PixmapMut,
    face: FontFace,
    size: f32,
    x: f32,
    baseline: f32,
    text: &str,
    color: Rgba,
) -> f32 {
    crate::ui::text::draw_text(pm, face, size, x, baseline, text, color)
}

/// Vẽ một ký tự của Segoe Fluent Icons, tâm ở (cx, cy).
pub fn draw_glyph_centered(pm: &mut PixmapMut, size: f32, ch: char, cx: f32, cy: f32, color: Rgba) {
    crate::ui::text::draw_glyph_centered(pm, size, ch, cx, cy, color)
}

// ---------------------------------------------------------------- hình

pub fn rounded_rect(x: f32, y: f32, w: f32, h: f32, r: f32) -> Option<Path> {
    let r = r.clamp(0.0, (w / 2.0).min(h / 2.0).max(0.0));
    let k = 0.5523 * r;
    let mut pb = PathBuilder::new();
    pb.move_to(x + r, y);
    pb.line_to(x + w - r, y);
    pb.cubic_to(x + w - r + k, y, x + w, y + r - k, x + w, y + r);
    pb.line_to(x + w, y + h - r);
    pb.cubic_to(x + w, y + h - r + k, x + w - r + k, y + h, x + w - r, y + h);
    pb.line_to(x + r, y + h);
    pb.cubic_to(x + r - k, y + h, x, y + h - r + k, x, y + h - r);
    pb.line_to(x, y + r);
    pb.cubic_to(x, y + r - k, x + r - k, y, x + r, y);
    pb.close();
    pb.finish()
}

fn paint(c: Rgba) -> Paint<'static> {
    let mut p = Paint::default();
    p.set_color_rgba8(c[0], c[1], c[2], c[3]);
    p.anti_alias = true;
    p
}

pub fn fill_path(pm: &mut PixmapMut, path: &Path, c: Rgba) {
    pm.fill_path(
        path,
        &paint(c),
        FillRule::Winding,
        Transform::identity(),
        None,
    );
}

pub fn stroke_path(pm: &mut PixmapMut, path: &Path, c: Rgba, width: f32) {
    let s = Stroke {
        width,
        ..Default::default()
    };
    pm.stroke_path(path, &paint(c), &s, Transform::identity(), None);
}

pub fn fill_rect(pm: &mut PixmapMut, x: f32, y: f32, w: f32, h: f32, c: Rgba) {
    if let Some(r) = Rect::from_xywh(x, y, w.max(0.0), h.max(0.0)) {
        let mut p = paint(c);
        p.anti_alias = false;
        pm.fill_rect(r, &p, Transform::identity(), None);
    }
}

pub fn fill_rrect(pm: &mut PixmapMut, x: f32, y: f32, w: f32, h: f32, r: f32, c: Rgba) {
    if let Some(p) = rounded_rect(x, y, w, h, r) {
        fill_path(pm, &p, c);
    }
}

/// Khung bo góc: nền `fill`, viền 1 px `stroke` nằm trọn trong (x, y, w, h).
pub fn card_box(pm: &mut PixmapMut, rect: (f32, f32, f32, f32), r: f32, fill: Rgba, stroke: Rgba) {
    let (x, y, w, h) = rect;
    if let Some(p) = rounded_rect(x + 0.5, y + 0.5, w - 1.0, h - 1.0, r) {
        fill_path(pm, &p, fill);
        stroke_path(pm, &p, stroke, 1.0);
    }
}

pub fn fill_circle(pm: &mut PixmapMut, cx: f32, cy: f32, r: f32, c: Rgba) {
    if let Some(p) = PathBuilder::from_circle(cx, cy, r) {
        fill_path(pm, &p, c);
    }
}

/// Chép ảnh 1:1 ở vị trí nguyên (giữ nét).
pub fn draw_image(pm: &mut PixmapMut, img: &Pixmap, x: f32, y: f32) {
    pm.draw_pixmap(
        x.round() as i32,
        y.round() as i32,
        img.as_ref(),
        &PixmapPaint::default(),
        Transform::identity(),
        None,
    );
}

// ---------------------------------------------------------------- bề mặt DIB

struct Surface {
    memdc: HDC,
    hbm: HBITMAP,
    old: HGDIOBJ,
    bits: *mut u8,
    w: i32,
    h: i32,
}

impl Surface {
    fn new(w: i32, h: i32) -> Option<Self> {
        unsafe {
            let screen = GetDC(None);
            let memdc = CreateCompatibleDC(Some(screen));
            ReleaseDC(None, screen);
            let bmi = BITMAPINFO {
                bmiHeader: BITMAPINFOHEADER {
                    biSize: std::mem::size_of::<BITMAPINFOHEADER>() as u32,
                    biWidth: w,
                    biHeight: -h,
                    biPlanes: 1,
                    biBitCount: 32,
                    biCompression: BI_RGB.0,
                    ..Default::default()
                },
                ..Default::default()
            };
            let mut bits: *mut core::ffi::c_void = std::ptr::null_mut();
            let Ok(hbm) = CreateDIBSection(Some(memdc), &bmi, DIB_RGB_COLORS, &mut bits, None, 0)
            else {
                let _ = DeleteDC(memdc);
                return None;
            };
            let old = SelectObject(memdc, hbm.into());
            Some(Surface {
                memdc,
                hbm,
                old,
                bits: bits as *mut u8,
                w,
                h,
            })
        }
    }

    fn bytes_mut(&mut self) -> &mut [u8] {
        let n = (self.w * self.h * 4) as usize;
        unsafe { std::slice::from_raw_parts_mut(self.bits, n) }
    }
}

impl Drop for Surface {
    fn drop(&mut self) {
        unsafe {
            SelectObject(self.memdc, self.old);
            let _ = DeleteObject(self.hbm.into());
            let _ = DeleteDC(self.memdc);
        }
    }
}

/// Một DIB duy nhất: tiny-skia vẽ thẳng vào (RGBA), `draw` đổi sang BGRA, `WM_PAINT` chỉ `blit`.
#[derive(Default)]
pub struct Canvas {
    surface: Option<Surface>,
}

impl Canvas {
    /// Xoá trong suốt, gọi `f` để vẽ, rồi đổi R và B tại chỗ cho GDI.
    pub fn draw(&mut self, w: i32, h: i32, f: impl FnOnce(&mut PixmapMut)) {
        let (w, h) = (w.max(1), h.max(1));
        if !self.surface.as_ref().is_some_and(|s| s.w == w && s.h == h) {
            self.surface = Surface::new(w, h);
        }
        let Some(s) = self.surface.as_mut() else {
            return;
        };
        let bytes = s.bytes_mut();
        bytes.fill(0);
        if let Some(mut pm) = PixmapMut::from_bytes(bytes, w as u32, h as u32) {
            f(&mut pm);
        }
        for px in s.bytes_mut().as_chunks_mut::<4>().0 {
            px.swap(0, 2);
        }
    }

    /// Đưa khung đã vẽ lên DC của cửa sổ (alpha nhân sẵn giữ nguyên để DWM trộn với Mica).
    pub fn blit(&self, hdc: HDC) {
        if let Some(s) = &self.surface {
            unsafe {
                let _ = BitBlt(hdc, 0, 0, s.w, s.h, Some(s.memdc), 0, 0, SRCCOPY);
            }
        }
    }
}

// ---------------------------------------------------------------- DWM

fn set_attr<T>(hwnd: HWND, attr: windows::Win32::Graphics::Dwm::DWMWINDOWATTRIBUTE, v: &T) -> bool {
    unsafe {
        DwmSetWindowAttribute(
            hwnd,
            attr,
            v as *const T as *const _,
            std::mem::size_of::<T>() as u32,
        )
        .is_ok()
    }
}

/// Khung DWM theo chế độ tối/sáng của ứng dụng.
pub fn set_dark_mode(hwnd: HWND, dark: bool) {
    let v: i32 = dark.into();
    set_attr(hwnd, DWMWA_USE_IMMERSIVE_DARK_MODE, &v);
}

fn enable_backdrop(hwnd: HWND, kind: DWM_SYSTEMBACKDROP_TYPE) -> bool {
    set_attr(hwnd, DWMWA_SYSTEMBACKDROP_TYPE, &kind)
}

/// Cửa sổ ứng dụng Windows 11: bo góc, khung mở rộng vào toàn vùng client ("tấm kính"),
/// nền Mica Alt (dự phòng Mica). Trả `true` khi có Mica; `false` thì phải tự tô nền đặc.
pub fn style_app_window_mica(hwnd: HWND, dark: bool) -> bool {
    set_dark_mode(hwnd, dark);
    set_attr(hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, &DWMWCP_ROUND);
    let glass = MARGINS {
        cxLeftWidth: -1,
        cxRightWidth: -1,
        cyTopHeight: -1,
        cyBottomHeight: -1,
    };
    if unsafe { DwmExtendFrameIntoClientArea(hwnd, &glass) }.is_err() {
        return false;
    }
    enable_backdrop(hwnd, DWMSBT_TABBEDWINDOW) || enable_backdrop(hwnd, DWMSBT_MAINWINDOW)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn wrap_text_breaks_on_words_and_caps_lines() {
        let f = FontFace::Regular;
        let text = "một hai ba bốn năm sáu bảy tám chín mười";
        let one = text_width(f, 14.0, "một hai ba");
        let lines = wrap_text(f, 14.0, text, one + 1.0, 10);
        assert!(lines.len() >= 3);
        assert!(lines.iter().all(|l| text_width(f, 14.0, l) <= one + 1.0));
        let capped = wrap_text(f, 14.0, text, one + 1.0, 2);
        assert_eq!(capped.len(), 2);
        assert!(capped[1].ends_with('…'));
    }
}
