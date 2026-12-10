//! Vẽ một khung hình của cửa sổ từ `Model` và hình học của `layout` (thẻ, công tắc, nút,
//! thanh tiến trình, hộp xác nhận, viền focus, nút ─/✕). Thuần: không gọi Win32 ngoài DirectWrite.

use std::cell::RefCell;

use tiny_skia::{Pixmap, PixmapMut};

use crate::detect::Bitness;
use crate::registry::{AddinLoad, OfficeApp};
use crate::ui::gfx::{self, FontFace, Rgba};
use crate::ui::icon_art;
use crate::ui::layout::{cards, footer_rect, layout, switch_rect, Card, R, TITLE_H};
use crate::ui::model::{Model, Screen, Target};
use crate::ui::strings as s;
use crate::ui::theme::Palette;

const FS_CAPTION: f32 = 12.0;
const FS_BODY: f32 = 14.0;
const FS_SUBTITLE: f32 = 20.0;
const FS_TITLE: f32 = 28.0;
const RADIUS_CONTROL: f32 = 4.0;
const RADIUS_CARD: f32 = 6.0;
const RADIUS_OVERLAY: f32 = 8.0;
const CLOSE_RED: Rgba = [196, 43, 28, 255];
const WHITE: Rgba = [255, 255, 255, 255];

// Segoe Fluent Icons
const GLYPH_MINIMIZE: char = '\u{E921}';
const GLYPH_CLOSE: char = '\u{E8BB}';
const GLYPH_INFO: char = '\u{E946}';
const GLYPH_DONE: char = '\u{E930}';
const GLYPH_ERROR: char = '\u{E783}';
const GLYPH_PC: char = '\u{E7F8}';
/// "Shield" của Segoe Fluent Icons / MDL2.
const GLYPH_SHIELD: char = '\u{EA18}';

struct Ctx<'a> {
    pal: &'a Palette,
    accent: Rgba,
    s: f32,
    hover: Option<Target>,
    pressed: Option<Target>,
}

impl Ctx<'_> {
    fn px(&self, v: f32) -> f32 {
        (v * self.s).round()
    }

    fn fs(&self, size: f32) -> f32 {
        (size * self.s).round()
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum ButtonKind {
    Primary,
    Secondary,
    Disabled,
}

/// Vẽ toàn bộ cửa sổ lên `pm` (đã xoá trong suốt: chỗ trống để lộ Mica).
#[allow(clippy::too_many_arguments)] // chữ ký do kế hoạch định sẵn
pub fn paint(
    pm: &mut PixmapMut,
    model: &Model,
    rects: &[(Target, R)],
    hover: Option<Target>,
    pressed: Option<Target>,
    pal: &Palette,
    accent: Rgba,
    scale: f32,
) {
    let cx = Ctx {
        pal,
        accent,
        s: scale,
        hover,
        pressed,
    };
    title_bar(pm, &cx);
    if model.screen == Screen::Confirm {
        // Trang Điều khiển mờ phía sau hộp xác nhận.
        let mut under = model.clone();
        under.screen = Screen::Control;
        under.focus = None;
        let idle = Ctx {
            hover: None,
            pressed: None,
            ..cx
        };
        page(pm, &idle, &under, &layout(&under, scale));
        let top = cx.px(TITLE_H);
        gfx::fill_rect(
            pm,
            0.0,
            top,
            pm.width() as f32,
            pm.height() as f32 - top,
            pal.smoke,
        );
    }
    page(pm, &cx, model, rects);
    for (t, r) in rects {
        if matches!(t, Target::Minimize | Target::Close) {
            caption_button(pm, &cx, *t, *r);
        }
    }
    if let Some(f) = model.focus {
        focus_ring(pm, &cx, model, rects, f);
    }
}

fn page(pm: &mut PixmapMut, cx: &Ctx, model: &Model, rects: &[(Target, R)]) {
    for (card, r) in cards(model, cx.s) {
        draw_card(pm, cx, model, card, r);
    }
    for (t, r) in rects {
        let kind = match t {
            Target::Minimize | Target::Close | Target::Master | Target::App(_) | Target::Strip => {
                continue
            }
            Target::Uninstall | Target::CancelUninstall => ButtonKind::Secondary,
            _ => ButtonKind::Primary,
        };
        let label = match t {
            Target::Install => s::INSTALL,
            Target::Retry => s::RETRY,
            Target::Done if matches!(model.screen, Screen::Uninstalled { .. }) => s::CLOSE,
            Target::Done => s::DONE,
            Target::Update => s::UPDATE,
            Target::Uninstall => s::UNINSTALL,
            Target::ConfirmUninstall => s::CONFIRM_YES,
            Target::CancelUninstall => s::CONFIRM_NO,
            Target::Close | Target::Minimize | Target::Master | Target::App(_) | Target::Strip => {
                continue
            }
        };
        // Nhấn chỉ hiện khi chuột còn trên nút (kéo ra ngoài thì nhả không bấm).
        let hovered = cx.hover == Some(*t);
        let state = (hovered, hovered && cx.pressed == Some(*t));
        button(pm, cx, *r, label, kind, state);
    }
    match &model.screen {
        Screen::Install if !model.can_install() => {
            let r = footer_rect(cx.s);
            button(pm, cx, r, s::INSTALL, ButtonKind::Disabled, (false, false));
            let reason = if model.state.office.is_err() {
                s::NO_OFFICE_REASON
            } else if !model.payload_ok() {
                s::NO_PAYLOAD_REASON
            } else {
                ""
            };
            footer_note(pm, cx, r, reason);
        }
        Screen::Control => {
            if let Some(i) = &model.state.installed {
                footer_note(pm, cx, footer_rect(cx.s), &s::version(&i.version));
            }
        }
        _ => {}
    }
}

/// Dòng chữ phụ bên trái nút ở chân trang (tối đa hai dòng, căn giữa theo chiều dọc nút).
fn footer_note(pm: &mut PixmapMut, cx: &Ctx, button: R, text: &str) {
    if text.is_empty() {
        return;
    }
    let left = cx.px(24.0);
    let fs = cx.fs(FS_CAPTION);
    let lines = gfx::wrap_text(
        FontFace::Regular,
        fs,
        text,
        button.x - cx.px(16.0) - left,
        2,
    );
    let line_h = cx.px(16.0);
    let mut y = button.y + button.h / 2.0 - line_h * (lines.len() as f32 - 1.0) / 2.0;
    for l in lines {
        text_mid(pm, FontFace::Regular, fs, left, y, &l, cx.pal.text2);
        y += line_h;
    }
}

// ---------------------------------------------------------------- chữ

/// Vẽ một dòng chữ căn giữa theo chiều dọc quanh `mid`; trả x sau chữ.
fn text_mid(
    pm: &mut PixmapMut,
    face: FontFace,
    fs: f32,
    x: f32,
    mid: f32,
    t: &str,
    c: Rgba,
) -> f32 {
    gfx::draw_text(pm, face, fs, x.round(), (mid + fs * 0.35).round(), t, c)
}

fn text_centered(pm: &mut PixmapMut, face: FontFace, fs: f32, cx: f32, mid: f32, t: &str, c: Rgba) {
    let w = gfx::text_width(face, fs, t);
    text_mid(pm, face, fs, cx - w / 2.0, mid, t, c);
}

/// Tiêu đề (Body) và mô tả (Caption, màu phụ) kiểu SettingsCard, căn giữa quanh `mid`.
fn header_desc(
    pm: &mut PixmapMut,
    cx: &Ctx,
    x: f32,
    mid: f32,
    max_w: f32,
    header: &str,
    desc: Option<(&str, Rgba)>,
) {
    let (hf, df) = (cx.fs(FS_BODY), cx.fs(FS_CAPTION));
    let header = gfx::fit_text(FontFace::Regular, hf, header, max_w);
    match desc {
        None => {
            text_mid(pm, FontFace::Regular, hf, x, mid, &header, cx.pal.text);
        }
        Some((d, color)) => {
            let d = gfx::fit_text(FontFace::Regular, df, d, max_w);
            text_mid(
                pm,
                FontFace::Regular,
                hf,
                x,
                mid - cx.px(9.0),
                &header,
                cx.pal.text,
            );
            text_mid(pm, FontFace::Regular, df, x, mid + cx.px(10.0), &d, color);
        }
    }
}

// ---------------------------------------------------------------- thẻ

fn rect_tuple(r: R) -> (f32, f32, f32, f32) {
    (r.x, r.y, r.w, r.h)
}

fn card_box(pm: &mut PixmapMut, cx: &Ctx, r: R) {
    gfx::card_box(
        pm,
        rect_tuple(r),
        RADIUS_CARD * cx.s,
        cx.pal.card,
        cx.pal.card_stroke,
    );
}

thread_local! {
    static ICONS: RefCell<Vec<Pixmap>> = const { RefCell::new(Vec::new()) };
}

/// Icon OffTab cỡ `size` px (vẽ một lần mỗi cỡ rồi giữ lại).
fn draw_icon(pm: &mut PixmapMut, size: f32, x: f32, y: f32) {
    let size = size.max(1.0) as u32;
    ICONS.with(|c| {
        let mut v = c.borrow_mut();
        if !v.iter().any(|p| p.width() == size) {
            if v.len() >= 6 {
                v.clear();
            }
            v.push(icon_art::render(size));
        }
        if let Some(img) = v.iter().find(|p| p.width() == size) {
            gfx::draw_image(pm, img, x, y);
        }
    });
}

fn app_tile(pm: &mut PixmapMut, cx: &Ctx, app: OfficeApp, x: f32, mid: f32) {
    let (color, letter) = match app {
        OfficeApp::Word => ([24, 90, 189, 255], "W"),
        OfficeApp::Excel => ([16, 124, 65, 255], "X"),
        OfficeApp::PowerPoint => ([196, 62, 28, 255], "P"),
    };
    let size = cx.px(32.0);
    let y = (mid - size / 2.0).round();
    gfx::fill_rrect(pm, x, y, size, size, RADIUS_CONTROL * cx.s, color);
    text_centered(
        pm,
        FontFace::SemiBold,
        cx.fs(16.0),
        x + size / 2.0,
        mid,
        letter,
        WHITE,
    );
}

fn bitness_short(b: Bitness) -> &'static str {
    match b {
        Bitness::X64 => "64-bit",
        Bitness::X86 => "32-bit",
    }
}

fn draw_card(pm: &mut PixmapMut, cx: &Ctx, model: &Model, card: Card, r: R) {
    let pal = cx.pal;
    let pad = cx.px(16.0);
    let mid = r.y + r.h / 2.0;
    let text_x = r.x + pad + cx.px(48.0);
    match card {
        Card::Hero => {
            let icon = cx.px(64.0);
            let ccx = r.x + r.w / 2.0;
            draw_icon(pm, icon, (ccx - icon / 2.0).round(), r.y + cx.px(8.0));
            text_centered(
                pm,
                FontFace::Display,
                cx.fs(FS_TITLE),
                ccx,
                r.y + cx.px(102.0),
                s::APP_NAME,
                pal.text,
            );
            text_centered(
                pm,
                FontFace::Regular,
                cx.fs(FS_BODY),
                ccx,
                r.y + cx.px(138.0),
                s::TAGLINE,
                pal.text2,
            );
        }
        Card::OfficeInfo => {
            card_box(pm, cx, r);
            gfx::draw_glyph_centered(
                pm,
                cx.fs(20.0),
                GLYPH_PC,
                r.x + pad + cx.px(16.0),
                mid,
                pal.text,
            );
            let desc = match &model.state.office {
                Ok(o) => {
                    let mut parts = vec![o.version.clone(), bitness_short(o.bitness).to_string()];
                    parts.extend(o.apps.iter().map(|a| a.label().to_string()));
                    (parts.join(" · "), pal.text2)
                }
                Err(e) => (e.clone(), pal.critical),
            };
            let max_w = r.x + r.w - pad - text_x;
            header_desc(
                pm,
                cx,
                text_x,
                mid,
                max_w,
                s::OFFICE_ON_THIS_PC,
                Some((&desc.0, desc.1)),
            );
        }
        Card::Note => {
            text_mid(
                pm,
                FontFace::Regular,
                cx.fs(FS_BODY),
                r.x,
                mid,
                s::NO_ADMIN_NOTE,
                pal.text2,
            );
        }
        Card::Banner => {
            card_box(pm, cx, r);
            gfx::draw_glyph_centered(
                pm,
                cx.fs(20.0),
                GLYPH_INFO,
                r.x + pad + cx.px(16.0),
                mid,
                cx.accent,
            );
            let v = model.update_to().unwrap_or_default();
            text_mid(
                pm,
                FontFace::SemiBold,
                cx.fs(FS_BODY),
                text_x,
                mid,
                &s::update_available(&v),
                pal.text,
            );
        }
        Card::Master => {
            card_box(pm, cx, r);
            let icon = cx.px(32.0);
            draw_icon(pm, icon, r.x + pad, (mid - icon / 2.0).round());
            let status = match (model.master_on(), model.state.host_running) {
                (false, _) => s::STATUS_OFF,
                (true, true) => s::STATUS_RUNNING,
                (true, false) if model.master_hint() => s::MASTER_ON_HINT,
                (true, false) => s::STATUS_IDLE,
            };
            let sw = switch_rect(r, cx.s);
            let max_w = sw.x - cx.px(64.0) - text_x;
            header_desc(
                pm,
                cx,
                text_x,
                mid,
                max_w,
                s::APP_NAME,
                Some((status, pal.text2)),
            );
            switch(pm, cx, sw, model.master_on(), true, Target::Master);
        }
        Card::App(app) => {
            card_box(pm, cx, r);
            app_tile(pm, cx, app, r.x + pad, mid);
            let load = model.state.installed.as_ref().map(|i| i.apps[app.index()]);
            let pending = s::app_pending(app);
            let desc = if load == Some(AddinLoad::DisabledByOffice) {
                Some((s::DISABLED_BY_OFFICE, pal.critical))
            } else if model.master_on() && model.app_pending(app) {
                Some((pending.as_str(), pal.text2))
            } else {
                None
            };
            let sw = switch_rect(r, cx.s);
            let max_w = sw.x - cx.px(64.0) - text_x;
            header_desc(pm, cx, text_x, mid, max_w, app.label(), desc);
            switch(
                pm,
                cx,
                sw,
                model.app_on(app),
                model.master_on(),
                Target::App(app),
            );
        }
        Card::Strip => {
            card_box(pm, cx, r);
            gfx::draw_glyph_centered(
                pm,
                cx.fs(20.0),
                GLYPH_SHIELD,
                r.x + pad + cx.px(16.0),
                mid,
                pal.text,
            );
            let sw = switch_rect(r, cx.s);
            let max_w = sw.x - cx.px(64.0) - text_x;
            header_desc(
                pm,
                cx,
                text_x,
                mid,
                max_w,
                s::STRIP_TITLE,
                Some((s::STRIP_DESC, pal.text2)),
            );
            switch(
                pm,
                cx,
                sw,
                model.strip_on(),
                model.master_on(),
                Target::Strip,
            );
        }
        Card::Message => message(pm, cx, model, r),
        Card::Progress => {
            let track_h = cx.px(1.0).max(1.0);
            let mid_y = (mid - track_h / 2.0).round();
            gfx::fill_rect(pm, r.x, mid_y, r.w, track_h, pal.text3);
            let (seg_x, seg_w) = (r.x + r.w * 0.35, r.w * 0.30);
            gfx::fill_rrect(
                pm,
                seg_x.round(),
                r.y,
                seg_w.round(),
                r.h,
                r.h / 2.0,
                cx.accent,
            );
        }
        Card::Dialog => dialog(pm, cx, r),
    }
}

/// Chữ giữa trang cho các màn chờ và màn kết quả.
fn message(pm: &mut PixmapMut, cx: &Ctx, model: &Model, r: R) {
    let pal = cx.pal;
    let ccx = r.x + r.w / 2.0;
    let busy = |pm: &mut PixmapMut, heading: &str, sub: Option<&str>| {
        text_centered(
            pm,
            FontFace::Display,
            cx.fs(FS_SUBTITLE),
            ccx,
            r.y + cx.px(40.0),
            heading,
            pal.text,
        );
        if let Some(sub) = sub {
            text_centered(
                pm,
                FontFace::Regular,
                cx.fs(FS_BODY),
                ccx,
                r.y + cx.px(72.0),
                sub,
                pal.text2,
            );
        }
    };
    let (glyph, color, heading, body): (char, Rgba, Option<&str>, String) = match &model.screen {
        Screen::Installing(stage) => return busy(pm, s::INSTALLING, Some(s::stage_text(*stage))),
        Screen::Working => return busy(pm, s::WORKING, None),
        Screen::Uninstalling => return busy(pm, s::UNINSTALLING, None),
        Screen::InstallDone => {
            let body = if model.finished_update() {
                s::UPDATE_DONE
            } else {
                s::INSTALL_DONE
            };
            (GLYPH_DONE, cx.accent, None, body.to_string())
        }
        Screen::InstallFailed(e) => (
            GLYPH_ERROR,
            pal.critical,
            Some(s::INSTALL_FAILED),
            e.clone(),
        ),
        Screen::Error(e) => (GLYPH_ERROR, pal.critical, Some(s::ERROR_TITLE), e.clone()),
        Screen::Uninstalled { leftovers } => {
            let body = if *leftovers > 0 {
                s::leftovers(*leftovers)
            } else {
                String::new()
            };
            (GLYPH_DONE, cx.accent, Some(s::UNINSTALLED), body)
        }
        _ => return,
    };
    gfx::draw_glyph_centered(pm, cx.fs(40.0), glyph, ccx, r.y + cx.px(20.0), color);
    let mut y = r.y + cx.px(68.0);
    if let Some(h) = heading {
        text_centered(
            pm,
            FontFace::Display,
            cx.fs(FS_SUBTITLE),
            ccx,
            y,
            h,
            pal.text,
        );
        y += cx.px(30.0);
    }
    let (fs, body_color) = if heading.is_some() {
        (cx.fs(FS_BODY), pal.text2)
    } else {
        (cx.fs(FS_BODY), pal.text)
    };
    for line in gfx::wrap_text(FontFace::Regular, fs, &body, r.w, 3) {
        text_centered(pm, FontFace::Regular, fs, ccx, y, &line, body_color);
        y += cx.px(20.0);
    }
}

/// Khung ContentDialog: phần trên nền `dialog`, chân nền `dialog_footer` chứa hai nút.
fn dialog(pm: &mut PixmapMut, cx: &Ctx, r: R) {
    let pal = cx.pal;
    let rad = RADIUS_OVERLAY * cx.s;
    gfx::fill_rrect(pm, r.x, r.y, r.w, r.h, rad, pal.dialog);
    let foot_h = cx.px(80.0);
    let fy = r.y + r.h - foot_h;
    gfx::fill_rrect(pm, r.x, fy, r.w, foot_h, rad, pal.dialog_footer);
    gfx::fill_rect(pm, r.x, fy, r.w, rad.ceil(), pal.dialog_footer);
    if let Some(p) = gfx::rounded_rect(r.x + 0.5, r.y + 0.5, r.w - 1.0, r.h - 1.0, rad) {
        gfx::stroke_path(pm, &p, pal.dialog_stroke, 1.0);
    }
    let pad = cx.px(24.0);
    let x = r.x + pad;
    text_mid(
        pm,
        FontFace::Display,
        cx.fs(FS_SUBTITLE),
        x,
        r.y + pad + cx.px(12.0),
        s::CONFIRM_TITLE,
        pal.text,
    );
    let fs = cx.fs(FS_BODY);
    let mut y = r.y + pad + cx.px(46.0);
    for line in gfx::wrap_text(FontFace::Regular, fs, s::CONFIRM_BODY, r.w - 2.0 * pad, 3) {
        text_mid(pm, FontFace::Regular, fs, x, y, &line, pal.text);
        y += cx.px(20.0);
    }
}

// ---------------------------------------------------------------- điều khiển

fn button(
    pm: &mut PixmapMut,
    cx: &Ctx,
    r: R,
    label: &str,
    kind: ButtonKind,
    (hovered, pressed): (bool, bool),
) {
    let pal = cx.pal;
    let rad = RADIUS_CONTROL * cx.s;
    let (fill, text) = match kind {
        ButtonKind::Primary => {
            let a = if pressed {
                204
            } else if hovered {
                230
            } else {
                255
            };
            let [r0, g0, b0, _] = cx.accent;
            ([r0, g0, b0, a], pal.text_on_accent)
        }
        ButtonKind::Secondary => (pal.control, if pressed { pal.text2 } else { pal.text }),
        ButtonKind::Disabled => (pal.accent_disabled, pal.text_on_accent_disabled),
    };
    if kind == ButtonKind::Secondary {
        gfx::card_box(pm, rect_tuple(r), rad, fill, pal.control_stroke);
        let over = if pressed {
            Some(pal.pressed)
        } else if hovered {
            Some(pal.hover)
        } else {
            None
        };
        if let Some(c) = over {
            gfx::fill_rrect(pm, r.x, r.y, r.w, r.h, rad, c);
        }
    } else {
        gfx::fill_rrect(pm, r.x, r.y, r.w, r.h, rad, fill);
    }
    let fs = cx.fs(FS_BODY);
    let t = gfx::fit_text(FontFace::Regular, fs, label, r.w - cx.px(16.0));
    text_centered(
        pm,
        FontFace::Regular,
        fs,
        r.x + r.w / 2.0,
        r.y + r.h / 2.0,
        &t,
        text,
    );
}

/// ToggleSwitch của WinUI (theo `draw_win11_switch` của WinDock) kèm chữ Bật/Tắt bên trái.
fn switch(pm: &mut PixmapMut, cx: &Ctx, sw: R, on: bool, enabled: bool, target: Target) {
    let pal = cx.pal;
    let s = cx.s;
    let hovered = enabled && (cx.hover == Some(target) || cx.pressed == Some(target));
    let mid = sw.y + sw.h / 2.0;
    let knob_r = if hovered { 7.0 } else { 6.0 } * s;
    if on {
        let fill = if enabled {
            cx.accent
        } else {
            pal.accent_disabled
        };
        gfx::fill_rrect(pm, sw.x, sw.y, sw.w, sw.h, sw.h / 2.0, fill);
        let knob = if enabled {
            pal.text_on_accent
        } else {
            pal.text_on_accent_disabled
        };
        gfx::fill_circle(pm, sw.x + sw.w - sw.h / 2.0, mid, knob_r, knob);
    } else {
        let ink = if enabled {
            pal.text2
        } else {
            pal.text_disabled
        };
        if let Some(p) =
            gfx::rounded_rect(sw.x + 0.5, sw.y + 0.5, sw.w - 1.0, sw.h - 1.0, sw.h / 2.0)
        {
            gfx::fill_path(pm, &p, pal.switch_off);
            if hovered {
                gfx::fill_path(pm, &p, pal.hover);
            }
            gfx::stroke_path(pm, &p, ink, s);
        }
        gfx::fill_circle(pm, sw.x + sw.h / 2.0, mid, knob_r, ink);
    }
    let fs = cx.fs(FS_BODY);
    let label = if on { s::ON } else { s::OFF };
    let w = gfx::text_width(FontFace::Regular, fs, label);
    let color = if enabled { pal.text } else { pal.text_disabled };
    text_mid(
        pm,
        FontFace::Regular,
        fs,
        sw.x - cx.px(12.0) - w,
        mid,
        label,
        color,
    );
}

// ---------------------------------------------------------------- thanh tiêu đề

fn title_bar(pm: &mut PixmapMut, cx: &Ctx) {
    let mid = cx.px(TITLE_H) / 2.0;
    let icon = cx.px(16.0);
    draw_icon(pm, icon, cx.px(16.0), (mid - icon / 2.0).round());
    text_mid(
        pm,
        FontFace::Regular,
        cx.fs(FS_CAPTION),
        cx.px(44.0),
        mid,
        s::APP_NAME,
        cx.pal.text,
    );
}

/// Nút ─ / ✕ kiểu Windows 11: nền nhạt khi hover, ✕ hover nền đỏ chữ trắng.
fn caption_button(pm: &mut PixmapMut, cx: &Ctx, t: Target, r: R) {
    let hovered = cx.hover == Some(t);
    let pressed = hovered && cx.pressed == Some(t);
    let close = t == Target::Close;
    let bg = match (close, hovered, pressed) {
        (_, false, _) => None,
        (true, true, false) => Some(CLOSE_RED),
        (true, true, true) => Some([196, 43, 28, 230]),
        (false, true, false) => Some(cx.pal.hover),
        (false, true, true) => Some(cx.pal.pressed),
    };
    if let Some(c) = bg {
        gfx::fill_rect(pm, r.x, r.y, r.w, r.h, c);
    }
    let color = if close && hovered {
        WHITE
    } else if pressed {
        cx.pal.text2
    } else {
        cx.pal.text
    };
    let glyph = if close { GLYPH_CLOSE } else { GLYPH_MINIMIZE };
    gfx::draw_glyph_centered(
        pm,
        cx.fs(10.0),
        glyph,
        r.x + r.w / 2.0,
        r.y + r.h / 2.0,
        color,
    );
}

/// Viền focus 2 px bao ngoài điều khiển (công tắc: bao công tắc thật, không phải vùng bấm).
fn focus_ring(pm: &mut PixmapMut, cx: &Ctx, model: &Model, rects: &[(Target, R)], f: Target) {
    let card = match f {
        Target::Master => Some(Card::Master),
        Target::App(a) => Some(Card::App(a)),
        Target::Strip => Some(Card::Strip),
        _ => None,
    };
    let (r, rad) = match card {
        Some(c) => {
            let Some((_, cr)) = cards(model, cx.s).into_iter().find(|(k, _)| *k == c) else {
                return;
            };
            let sw = switch_rect(cr, cx.s);
            (sw, sw.h / 2.0)
        }
        None => {
            let Some((_, r)) = rects.iter().find(|(t, _)| *t == f) else {
                return;
            };
            (*r, RADIUS_CONTROL * cx.s)
        }
    };
    let g = cx.px(2.0);
    if let Some(p) = gfx::rounded_rect(r.x - g, r.y - g, r.w + 2.0 * g, r.h + 2.0 * g, rad + g) {
        gfx::stroke_path(pm, &p, cx.pal.focus, g);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::cli::GuiStart;
    use crate::install::Stage;
    use crate::registry::AddinLoad;
    use crate::ui::fixtures::*;
    use crate::ui::layout::{layout, WINDOW_H, WINDOW_W};
    use crate::ui::model::{KeyIntent, Model, Screen, UiEvent};
    use crate::ui::theme::palette;
    use tiny_skia::Pixmap;

    const ACCENT: Rgba = [0, 103, 192, 255];

    /// Mỗi màn hình kèm một tên ngắn (dùng cho ảnh PNG).
    fn screens() -> Vec<(&'static str, Model)> {
        let ctl = |st| Model::new(st, OWN, GuiStart::Auto, true);
        let with = |screen: Screen| {
            let mut m = ctl(installed("0.2.0", true, all_on()));
            m.screen = screen;
            m
        };
        let mut pending = ctl(installed(
            "0.2.0",
            true,
            [AddinLoad::On, AddinLoad::DisabledByOffice, AddinLoad::Off],
        ));
        pending.handle(UiEvent::Click(Target::App(OfficeApp::PowerPoint)));
        pending.handle(UiEvent::JobFinished(Ok(())));
        pending.handle(UiEvent::Key(KeyIntent::Next));
        vec![
            ("install", Model::new(fresh(), OWN, GuiStart::Auto, true)),
            ("install-no-payload", Model::new(fresh(), OWN, GuiStart::Auto, false)),
            ("install-no-office", Model::new(no_office(), OWN, GuiStart::Auto, true)),
            ("installing", with(Screen::Installing(Stage::Registering))),
            ("install-failed", with(Screen::InstallFailed("Không ghi được 'C:\\Users\\x\\AppData\\Local\\OffTab\\bin\\offtab.exe': Access is denied. (os error 5)".into()))),
            ("install-done", with(Screen::InstallDone)),
            ("control", ctl(installed("0.2.0", true, all_on()))),
            ("control-update", ctl(installed("0.1.0", true, all_on()))),
            ("control-master-off", ctl(installed("0.2.0", false, [AddinLoad::Off; 3]))),
            ("control-pending", pending),
            ("working", with(Screen::Working)),
            ("confirm", Model::new(installed("0.2.0", true, all_on()), OWN, GuiStart::UninstallConfirm, true)),
            ("uninstalling", with(Screen::Uninstalling)),
            ("uninstalled", with(Screen::Uninstalled { leftovers: 1 })),
            ("error", with(Screen::Error("Không đặt được LoadBehavior.".into()))),
        ]
    }

    fn render(m: &Model, dark: bool, scale: f32, hover: Option<Target>) -> Pixmap {
        let (w, h) = ((WINDOW_W * scale) as u32, (WINDOW_H * scale) as u32);
        let mut pm = Pixmap::new(w, h).unwrap();
        let rects = layout(m, scale);
        paint(
            &mut pm.as_mut(),
            m,
            &rects,
            hover,
            None,
            &palette(dark),
            ACCENT,
            scale,
        );
        pm
    }

    #[test]
    fn paints_every_screen_without_panicking() {
        let all = screens();
        for (name, m) in &all {
            for dark in [false, true] {
                let hover = m.targets().first().copied();
                let pm = render(m, dark, 2.0, hover);
                assert_eq!((pm.width(), pm.height()), (1120, 1200));
                let drawn = pm.pixels().iter().filter(|p| p.alpha() > 0).count();
                assert!(drawn > 1000, "{name} dark={dark}: {drawn} px");
            }
        }
        let names: Vec<_> = all
            .iter()
            .map(|(_, m)| std::mem::discriminant(&m.screen))
            .collect();
        for s in [
            Screen::Install,
            Screen::Installing(Stage::Copying),
            Screen::InstallFailed(String::new()),
            Screen::InstallDone,
            Screen::Control,
            Screen::Working,
            Screen::Confirm,
            Screen::Uninstalling,
            Screen::Uninstalled { leftovers: 0 },
            Screen::Error(String::new()),
        ] {
            assert!(
                names.contains(&std::mem::discriminant(&s)),
                "{s:?} not painted"
            );
        }
    }

    #[test]
    fn the_close_button_turns_red_on_hover() {
        let m = Model::new(fresh(), OWN, GuiStart::Auto, true);
        let rects = layout(&m, 1.0);
        let (_, r) = rects.iter().find(|(t, _)| *t == Target::Close).unwrap();
        let pm = render(&m, false, 1.0, Some(Target::Close));
        let px = pm.pixel((r.x + 3.0) as u32, (r.y + 3.0) as u32).unwrap();
        assert_eq!(
            (px.red(), px.green(), px.blue(), px.alpha()),
            (196, 43, 28, 255)
        );
    }

    /// Ảnh PNG của mọi màn hình ở hai bộ màu, trên nền dự phòng (thay cho Mica) để xem bằng mắt.
    /// `OFFTAB_UI_DUMP=<thư mục> cargo test -p offtab-setup dump_png -- --ignored`
    #[test]
    #[ignore]
    fn dump_png() {
        let Ok(dir) = std::env::var("OFFTAB_UI_DUMP") else {
            return;
        };
        std::fs::create_dir_all(&dir).unwrap();
        for (name, m) in screens() {
            for dark in [false, true] {
                let pm = render(&m, dark, 2.0, None);
                let bg = palette(dark).fallback_bg;
                let mut out = Pixmap::new(pm.width(), pm.height()).unwrap();
                out.fill(tiny_skia::Color::from_rgba8(bg[0], bg[1], bg[2], 255));
                out.draw_pixmap(
                    0,
                    0,
                    pm.as_ref(),
                    &tiny_skia::PixmapPaint::default(),
                    tiny_skia::Transform::identity(),
                    None,
                );
                let theme = if dark { "dark" } else { "light" };
                out.save_png(format!("{dir}/{name}-{theme}.png")).unwrap();
            }
        }
    }
}
