//! Icon OffTab Setup (kiểu Fluent), vẽ bằng tiny-skia.
//! Dùng chung cho `.res` của exe (build.rs include bằng `#[path]`) và cửa sổ.
//! File này chỉ được phụ thuộc `tiny_skia`.

#![allow(dead_code)] // build.rs và ứng dụng dùng hai tập con khác nhau

use tiny_skia::{
    Color, FillRule, GradientStop, LinearGradient, Paint, Path, PathBuilder, Pixmap, Point, Shader,
    SpreadMode, Transform,
};

/// Các cỡ nhúng vào resource icon của exe.
pub const RESOURCE_SIZES: [u32; 6] = [16, 20, 24, 32, 48, 256];

/// Cỡ nhỏ dùng bản vẽ đơn giản để vẫn sắc nét.
pub fn is_small(size: u32) -> bool {
    size <= 24
}

fn rgba(r: u8, g: u8, b: u8, a: u8) -> Color {
    Color::from_rgba8(r, g, b, a)
}

fn rrect(x: f32, y: f32, w: f32, h: f32, r: f32) -> Option<Path> {
    let r = r.min(w / 2.0).min(h / 2.0).max(0.0);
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

fn solid(c: Color) -> Paint<'static> {
    let mut p = Paint::default();
    p.set_color(c);
    p.anti_alias = true;
    p
}

fn vertical(y0: f32, y1: f32, stops: Vec<GradientStop>) -> Paint<'static> {
    let shader = LinearGradient::new(
        Point::from_xy(0.0, y0),
        Point::from_xy(0.0, y1),
        stops,
        SpreadMode::Pad,
        Transform::identity(),
    )
    .unwrap_or(Shader::SolidColor(Color::BLACK));
    Paint {
        shader,
        anti_alias: true,
        ..Paint::default()
    }
}

fn fill(pm: &mut Pixmap, path: &Option<Path>, paint: &Paint) {
    if let Some(p) = path {
        pm.fill_path(p, paint, FillRule::Winding, Transform::identity(), None);
    }
}

/// Vẽ icon OffTab ở cỡ `size` x `size` px (premultiplied RGBA): ô bo góc xanh Office
/// (#2B7CD3 -> #185ABD) với ba thẻ tab trắng phía trên, thẻ giữa đang hoạt động.
pub fn render(size: u32) -> Pixmap {
    let n = size.max(1);
    let mut pm = Pixmap::new(n, n).expect("icon size > 0");
    let s = n as f32;
    let inset = (s * 0.06).max(1.0);
    let t = s - 2.0 * inset;
    let tile = rrect(inset, inset, t, t, t * 0.22);
    fill(
        &mut pm,
        &tile,
        &vertical(
            inset,
            inset + t,
            vec![
                GradientStop::new(0.0, rgba(0x2B, 0x7C, 0xD3, 255)),
                GradientStop::new(1.0, rgba(0x18, 0x5A, 0xBD, 255)),
            ],
        ),
    );

    // Ba thẻ tab: rộng 24% ô, cách nhau 4%, bắt đầu ở 10% ô.
    let (tw, gap) = (t * 0.24, t * 0.04);
    let ty = inset + t * 0.26;
    let th = t * 0.22;
    let x0 = inset + t * 0.10;
    for i in 0..3 {
        let alpha = if i == 1 {
            255
        } else if is_small(n) {
            170
        } else {
            140
        };
        let x = x0 + i as f32 * (tw + gap);
        fill(
            &mut pm,
            &rrect(x, ty, tw, th, th * 0.35),
            &solid(rgba(255, 255, 255, alpha)),
        );
    }
    if !is_small(n) {
        // Thân trang bên dưới thanh tab.
        let by = ty + th + t * 0.04;
        fill(
            &mut pm,
            &rrect(x0, by, t * 0.80, t * 0.22, t * 0.06),
            &solid(rgba(255, 255, 255, 70)),
        );
    }
    pm
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn renders_every_resource_size() {
        for &sz in &RESOURCE_SIZES {
            let pm = render(sz);
            assert_eq!((pm.width(), pm.height()), (sz, sz));
            assert!(pm.pixels().iter().any(|p| p.alpha() > 0), "size {sz}");
        }
    }
}
