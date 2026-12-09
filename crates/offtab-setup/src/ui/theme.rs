//! Bộ màu sáng/tối kiểu WinUI 3 và đọc chế độ, màu nhấn của Windows.
//! Tối: token của WinDock `src/theme.rs`. Sáng: token WinUI light.

use windows::core::w;
use windows::Win32::System::Registry::{
    RegGetValueW, HKEY_CURRENT_USER, RRF_RT_REG_BINARY, RRF_RT_REG_DWORD,
};

pub use crate::ui::gfx::Rgba;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Palette {
    pub text: Rgba,
    pub text2: Rgba,
    pub text3: Rgba,
    pub text_disabled: Rgba,
    pub card: Rgba,
    pub card_stroke: Rgba,
    pub control: Rgba,
    pub control_stroke: Rgba,
    pub hover: Rgba,
    pub pressed: Rgba,
    /// Nền đặc khi không có Mica (cũng là nền giả lập Mica trong ảnh test).
    pub fallback_bg: Rgba,
    pub text_on_accent: Rgba,
    pub accent_disabled: Rgba,
    pub text_on_accent_disabled: Rgba,
    /// Nền công tắc ở trạng thái tắt.
    pub switch_off: Rgba,
    /// Viền focus 2 px.
    pub focus: Rgba,
    pub dialog: Rgba,
    pub dialog_footer: Rgba,
    pub dialog_stroke: Rgba,
    /// Lớp phủ sau hộp xác nhận.
    pub smoke: Rgba,
    /// Màu báo lỗi (SystemFillColorCritical).
    pub critical: Rgba,
}

pub fn palette(dark: bool) -> Palette {
    if dark {
        Palette {
            text: [255, 255, 255, 255],
            text2: [255, 255, 255, 200],
            text3: [255, 255, 255, 139],
            text_disabled: [255, 255, 255, 93],
            card: [255, 255, 255, 13],
            card_stroke: [0, 0, 0, 26],
            control: [255, 255, 255, 15],
            control_stroke: [255, 255, 255, 18],
            hover: [255, 255, 255, 15],
            pressed: [255, 255, 255, 11],
            fallback_bg: [32, 32, 32, 255],
            text_on_accent: [0, 0, 0, 255],
            accent_disabled: [255, 255, 255, 40],
            text_on_accent_disabled: [255, 255, 255, 135],
            switch_off: [0, 0, 0, 26],
            focus: [255, 255, 255, 255],
            dialog: [43, 43, 43, 255],
            dialog_footer: [32, 32, 32, 255],
            dialog_stroke: [117, 117, 117, 102],
            smoke: [0, 0, 0, 77],
            critical: [255, 153, 164, 255],
        }
    } else {
        Palette {
            text: [0, 0, 0, 228],
            text2: [0, 0, 0, 158],
            text3: [0, 0, 0, 114],
            text_disabled: [0, 0, 0, 92],
            card: [255, 255, 255, 179],
            card_stroke: [0, 0, 0, 15],
            control: [255, 255, 255, 179],
            control_stroke: [0, 0, 0, 15],
            hover: [0, 0, 0, 9],
            pressed: [0, 0, 0, 6],
            fallback_bg: [0xF3, 0xF3, 0xF3, 255],
            text_on_accent: [255, 255, 255, 255],
            accent_disabled: [0, 0, 0, 55],
            text_on_accent_disabled: [255, 255, 255, 255],
            switch_off: [0, 0, 0, 6],
            focus: [0, 0, 0, 228],
            dialog: [255, 255, 255, 255],
            dialog_footer: [243, 243, 243, 255],
            dialog_stroke: [117, 117, 117, 102],
            smoke: [0, 0, 0, 77],
            critical: [196, 43, 28, 255],
        }
    }
}

const PERSONALIZE: windows::core::PCWSTR =
    w!(r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize");
const ACCENT_KEY: windows::core::PCWSTR =
    w!(r"Software\Microsoft\Windows\CurrentVersion\Explorer\Accent");

/// Ứng dụng đang theo chế độ tối (`AppsUseLightTheme` == 0). Thiếu giá trị = sáng.
pub fn system_dark() -> bool {
    let mut v = 1u32;
    let mut n = 4u32;
    let r = unsafe {
        RegGetValueW(
            HKEY_CURRENT_USER,
            PERSONALIZE,
            w!("AppsUseLightTheme"),
            RRF_RT_REG_DWORD,
            None,
            Some(&mut v as *mut u32 as *mut _),
            Some(&mut n),
        )
    };
    r.is_ok() && v == 0
}

/// Màu nhấn theo cách WinUI chọn từ bảng 8 sắc của Windows (`AccentPalette`, RGBA mỗi sắc):
/// tối dùng Light2 (số 1), sáng dùng Dark1 (số 4).
pub fn accent_from_palette(blob: &[u8], dark: bool) -> Option<Rgba> {
    let i = if dark { 1 } else { 4 } * 4;
    let c = blob.get(i..i + 3)?;
    Some([c[0], c[1], c[2], 255])
}

/// Màu nhấn hệ thống cho bộ màu tối/sáng; không đọc được thì dùng xanh mặc định của Windows.
pub fn accent(dark: bool) -> Rgba {
    let mut blob = [0u8; 32];
    let mut n = blob.len() as u32;
    let r = unsafe {
        RegGetValueW(
            HKEY_CURRENT_USER,
            ACCENT_KEY,
            w!("AccentPalette"),
            RRF_RT_REG_BINARY,
            None,
            Some(blob.as_mut_ptr() as *mut _),
            Some(&mut n),
        )
    };
    let read = r
        .is_ok()
        .then(|| accent_from_palette(&blob[..n as usize], dark))
        .flatten();
    read.unwrap_or(if dark {
        [0x4C, 0xC2, 0xFF, 255]
    } else {
        [0x00, 0x67, 0xC0, 255]
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Trộn `top` (RGBA thẳng) lên nền đục `under`, trả về độ sáng xám trung bình.
    fn over(top: Rgba, under: [f32; 3]) -> [f32; 3] {
        let a = top[3] as f32 / 255.0;
        [0, 1, 2].map(|i| top[i] as f32 * a + under[i] * (1.0 - a))
    }

    fn gray(c: [f32; 3]) -> f32 {
        (c[0] + c[1] + c[2]) / 3.0
    }

    #[test]
    fn light_and_dark_palettes_keep_text_readable() {
        for dark in [false, true] {
            let p = palette(dark);
            let bg = [0, 1, 2].map(|i| p.fallback_bg[i] as f32);
            let card = over(p.card, bg);
            let text = over(p.text, card);
            let diff = (gray(text) - gray(card)).abs();
            assert!(diff >= 150.0, "dark={dark}: text vs card {diff}");
            let text2 = over(p.text2, card);
            assert!((gray(text2) - gray(card)).abs() >= 100.0, "dark={dark}");
        }
    }

    #[test]
    fn light_palette_uses_the_winui_light_tokens() {
        let p = palette(false);
        assert_eq!(p.text, [0, 0, 0, 228]);
        assert_eq!(p.text2, [0, 0, 0, 158]);
        assert_eq!(p.text3, [0, 0, 0, 114]);
        assert_eq!(p.text_disabled, [0, 0, 0, 92]);
        assert_eq!(p.card, [255, 255, 255, 179]);
        assert_eq!(p.card_stroke, [0, 0, 0, 15]);
        assert_eq!(p.control, [255, 255, 255, 179]);
        assert_eq!(p.control_stroke, [0, 0, 0, 15]);
        assert_eq!(p.hover, [0, 0, 0, 9]);
        assert_eq!(p.pressed, [0, 0, 0, 6]);
        assert_eq!(p.fallback_bg, [0xF3, 0xF3, 0xF3, 255]);
        let d = palette(true);
        assert_eq!(d.text, [255, 255, 255, 255]);
        assert_eq!(d.card, [255, 255, 255, 13]);
        assert_eq!(d.fallback_bg, [32, 32, 32, 255]);
    }

    #[test]
    fn accent_palette_picks_light2_in_dark_and_dark1_in_light() {
        let mut blob = [0u8; 32];
        for (i, px) in blob.as_chunks_mut::<4>().0.iter_mut().enumerate() {
            *px = [i as u8, 10, 20, 0];
        }
        assert_eq!(accent_from_palette(&blob, true), Some([1, 10, 20, 255]));
        assert_eq!(accent_from_palette(&blob, false), Some([4, 10, 20, 255]));
        assert_eq!(accent_from_palette(&blob[..8], false), None);
    }
}
