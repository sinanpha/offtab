//! Hình học cửa sổ (đơn vị logical nhân `scale` rồi làm tròn) và tìm vùng bấm.

use crate::ui::model::{Model, Screen, Target};

pub const WINDOW_W: f32 = 560.0;
pub const WINDOW_H: f32 = 600.0;
pub const TITLE_H: f32 = 32.0;

const MARGIN: f32 = 24.0;
const CONTENT_W: f32 = WINDOW_W - 2.0 * MARGIN;
const CARD_H: f32 = 68.0;
const CARD_PAD: f32 = 16.0;
const GAP_IN_GROUP: f32 = 4.0;
const GAP_BETWEEN_GROUPS: f32 = 16.0;
const SWITCH_W: f32 = 40.0;
const SWITCH_H: f32 = 20.0;
const BUTTON_H: f32 = 32.0;
const BUTTON_W: f32 = 120.0;
const CAPTION_W: f32 = 46.0;
const TOP: f32 = TITLE_H + 16.0;
const FOOTER_Y: f32 = WINDOW_H - MARGIN - BUTTON_H;

#[derive(Debug, Clone, Copy, PartialEq)]
pub struct R {
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
}

/// Vùng vẽ không bấm được (thẻ, văn bản, thanh tiến trình) để cửa sổ dùng chung hình học.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Card {
    Hero,
    OfficeInfo,
    Note,
    Banner,
    Master,
    App(crate::registry::OfficeApp),
    Strip,
    Message,
    Progress,
    Dialog,
}

/// Cạnh làm tròn trước rồi mới suy ra cỡ, nên hai vùng sát nhau không bao giờ chồng.
fn r(x: f32, y: f32, w: f32, h: f32, s: f32) -> R {
    let (x0, y0) = ((x * s).round(), (y * s).round());
    let (x1, y1) = (((x + w) * s).round(), ((y + h) * s).round());
    R {
        x: x0,
        y: y0,
        w: x1 - x0,
        h: y1 - y0,
    }
}

fn footer_button(right_x: f32) -> (f32, f32, f32, f32) {
    (right_x - BUTTON_W, FOOTER_Y, BUTTON_W, BUTTON_H)
}

struct Frame {
    hits: Vec<(Target, R)>,
    cards: Vec<(Card, R)>,
}

fn build(model: &Model, s: f32) -> Frame {
    let mut f = Frame {
        hits: Vec::new(),
        cards: Vec::new(),
    };
    let right = MARGIN + CONTENT_W;
    let button = |f: &mut Frame, t: Target, (x, y, w, h): (f32, f32, f32, f32)| {
        f.hits.push((t, r(x, y, w, h, s)));
    };
    let footer = footer_button(right);
    match &model.screen {
        Screen::Install => {
            f.cards
                .push((Card::Hero, r(MARGIN, TOP, CONTENT_W, 160.0, s)));
            let y = TOP + 160.0 + GAP_BETWEEN_GROUPS;
            f.cards
                .push((Card::OfficeInfo, r(MARGIN, y, CONTENT_W, CARD_H, s)));
            let y = y + CARD_H + GAP_BETWEEN_GROUPS;
            f.cards.push((Card::Note, r(MARGIN, y, CONTENT_W, 24.0, s)));
            if model.can_install() {
                button(&mut f, Target::Install, footer);
            }
        }
        Screen::Installing(_) | Screen::Working | Screen::Uninstalling => {
            f.cards
                .push((Card::Message, r(MARGIN, 200.0, CONTENT_W, 96.0, s)));
            f.cards
                .push((Card::Progress, r(MARGIN, 312.0, CONTENT_W, 4.0, s)));
        }
        Screen::InstallFailed(_)
        | Screen::InstallDone
        | Screen::Error(_)
        | Screen::Uninstalled { .. } => {
            f.cards
                .push((Card::Message, r(MARGIN, 200.0, CONTENT_W, 120.0, s)));
            // "Đóng" sau khi gỡ là `Done`, không phải `Close`, để khỏi lẫn với ✕ của thanh tiêu đề.
            let t = match &model.screen {
                Screen::InstallFailed(_) => Target::Retry,
                _ => Target::Done,
            };
            button(&mut f, t, footer);
        }
        Screen::Control => {
            let mut y = TOP;
            if model.update_to().is_some() {
                f.cards
                    .push((Card::Banner, r(MARGIN, y, CONTENT_W, CARD_H, s)));
                let bx = right - CARD_PAD - BUTTON_W;
                button(
                    &mut f,
                    Target::Update,
                    (bx, y + (CARD_H - BUTTON_H) / 2.0, BUTTON_W, BUTTON_H),
                );
                y += CARD_H + GAP_BETWEEN_GROUPS;
            }
            f.cards
                .push((Card::Master, r(MARGIN, y, CONTENT_W, CARD_H, s)));
            f.hits.push((Target::Master, switch_hit(right, y, s)));
            y += CARD_H + GAP_BETWEEN_GROUPS;
            let master = model.master_on();
            for app in model.app_rows() {
                f.cards
                    .push((Card::App(app), r(MARGIN, y, CONTENT_W, CARD_H, s)));
                if master {
                    f.hits.push((Target::App(app), switch_hit(right, y, s)));
                }
                y += CARD_H + GAP_IN_GROUP;
            }
            y += GAP_BETWEEN_GROUPS - GAP_IN_GROUP;
            f.cards
                .push((Card::Strip, r(MARGIN, y, CONTENT_W, CARD_H, s)));
            if master {
                f.hits.push((Target::Strip, switch_hit(right, y, s)));
            }
            button(&mut f, Target::Uninstall, footer);
        }
        Screen::Confirm => {
            let (dx, dy, dw, dh) = (80.0, 180.0, 400.0, 200.0);
            f.cards.push((Card::Dialog, r(dx, dy, dw, dh, s)));
            let by = dy + dh - CARD_PAD - BUTTON_H;
            let cancel_x = dx + dw - CARD_PAD - BUTTON_W;
            let yes_x = cancel_x - 8.0 - BUTTON_W;
            button(
                &mut f,
                Target::ConfirmUninstall,
                (yes_x, by, BUTTON_W, BUTTON_H),
            );
            button(
                &mut f,
                Target::CancelUninstall,
                (cancel_x, by, BUTTON_W, BUTTON_H),
            );
        }
    }
    f.hits.push((
        Target::Minimize,
        r(WINDOW_W - 2.0 * CAPTION_W, 0.0, CAPTION_W, TITLE_H, s),
    ));
    f.hits.push((
        Target::Close,
        r(WINDOW_W - CAPTION_W, 0.0, CAPTION_W, TITLE_H, s),
    ));
    f
}

/// Công tắc 40×20 cách mép phải thẻ 16, vùng bấm nới ra 56×32 cho dễ trúng (vẫn nằm trong thẻ).
fn switch_hit(right: f32, card_y: f32, s: f32) -> R {
    let sx = right - CARD_PAD - SWITCH_W;
    let sy = card_y + (CARD_H - SWITCH_H) / 2.0;
    r(sx - 8.0, sy - 6.0, SWITCH_W + 16.0, SWITCH_H + 12.0, s)
}

/// Công tắc thật (40×20) bên trong vùng bấm của nó, để vẽ.
pub fn switch_rect(card: R, scale: f32) -> R {
    r(
        card.x + card.w - (CARD_PAD + SWITCH_W) * scale,
        card.y + (card.h - SWITCH_H * scale) / 2.0,
        SWITCH_W * scale,
        SWITCH_H * scale,
        1.0,
    )
}

/// Chỗ của nút chính ở chân trang (để vẽ nút Cài đặt bị khoá, vốn không có trong `layout`).
pub fn footer_rect(scale: f32) -> R {
    let (x, y, w, h) = footer_button(MARGIN + CONTENT_W);
    r(x, y, w, h, scale)
}

/// Vùng bấm theo thứ tự vẽ, gồm cả nút ─ và ✕.
pub fn layout(model: &Model, scale: f32) -> Vec<(Target, R)> {
    build(model, scale).hits
}

/// Thẻ và vùng chữ của màn hình hiện tại (không bấm được).
pub fn cards(model: &Model, scale: f32) -> Vec<(Card, R)> {
    build(model, scale).cards
}

pub fn hit(rects: &[(Target, R)], x: f32, y: f32) -> Option<Target> {
    rects
        .iter()
        .find(|(_, r)| x >= r.x && x < r.x + r.w && y >= r.y && y < r.y + r.h)
        .map(|(t, _)| *t)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::cli::GuiStart;
    use crate::ui::fixtures::*;
    use crate::ui::model::*;

    fn variants() -> Vec<Model> {
        let mut v = vec![
            Model::new(fresh(), OWN, GuiStart::Auto, true),
            Model::new(no_office(), OWN, GuiStart::Auto, true),
            Model::new(fresh(), OWN, GuiStart::Auto, false),
            Model::new(
                installed("0.2.0", true, all_on()),
                OWN,
                GuiStart::Auto,
                true,
            ),
            Model::new(
                installed("0.1.0", true, all_on()),
                OWN,
                GuiStart::Auto,
                true,
            ),
            Model::new(
                installed("0.1.0", false, all_on()),
                OWN,
                GuiStart::Auto,
                true,
            ),
            Model::new(
                installed("0.2.0", true, all_on()),
                OWN,
                GuiStart::UninstallConfirm,
                true,
            ),
        ];
        for n in 1..=3 {
            let mut st = installed("0.2.0", true, all_on());
            st.office = office_ok(&crate::registry::OfficeApp::ALL[..n]);
            v.push(Model::new(st, OWN, GuiStart::Auto, true));
        }
        for screen in [
            Screen::Installing(crate::install::Stage::Copying),
            Screen::InstallFailed("x".into()),
            Screen::InstallDone,
            Screen::Working,
            Screen::Uninstalling,
            Screen::Uninstalled { leftovers: 2 },
            Screen::Error("x".into()),
        ] {
            let mut m = Model::new(
                installed("0.2.0", true, all_on()),
                OWN,
                GuiStart::Auto,
                true,
            );
            m.screen = screen;
            v.push(m);
        }
        v
    }

    #[test]
    fn layout_fits_and_never_overlaps_at_common_scales() {
        for scale in [1.0f32, 1.25, 1.5, 2.0] {
            for m in variants() {
                let rects = layout(&m, scale);
                let (w, h) = (WINDOW_W * scale, WINDOW_H * scale);
                for (t, r) in &rects {
                    assert!(r.w > 0.0 && r.h > 0.0, "{t:?} empty at {scale}");
                    assert!(
                        r.x >= 0.0 && r.y >= 0.0 && r.x + r.w <= w && r.y + r.h <= h,
                        "{t:?} {r:?} outside at {scale} on {:?}",
                        m.screen
                    );
                }
                for (i, (ta, a)) in rects.iter().enumerate() {
                    for (tb, b) in &rects[i + 1..] {
                        let apart = a.x + a.w <= b.x
                            || b.x + b.w <= a.x
                            || a.y + a.h <= b.y
                            || b.y + b.h <= a.y;
                        assert!(apart, "{ta:?} overlaps {tb:?} at {scale} on {:?}", m.screen);
                    }
                }
            }
        }
    }

    #[test]
    fn layout_lists_every_target_plus_the_title_buttons() {
        for m in variants() {
            let rects = layout(&m, 1.0);
            for t in m.targets() {
                assert!(
                    rects.iter().any(|(x, _)| *x == t),
                    "{t:?} missing on {:?}",
                    m.screen
                );
            }
            for (t, _) in &rects {
                let ok = matches!(t, Target::Minimize | Target::Close) || m.targets().contains(t);
                assert!(ok, "{t:?} has a rect but is not a target on {:?}", m.screen);
            }
            assert!(rects.iter().any(|(t, _)| *t == Target::Minimize));
            assert!(rects.iter().any(|(t, _)| *t == Target::Close));
        }
    }

    #[test]
    fn hit_finds_the_toggle_of_each_app() {
        let m = Model::new(
            installed("0.2.0", true, all_on()),
            OWN,
            GuiStart::Auto,
            true,
        );
        for scale in [1.0f32, 1.5] {
            let rects = layout(&m, scale);
            for app in crate::registry::OfficeApp::ALL {
                let (_, r) = rects.iter().find(|(t, _)| *t == Target::App(app)).unwrap();
                let (cx, cy) = (r.x + r.w / 2.0, r.y + r.h / 2.0);
                assert_eq!(hit(&rects, cx, cy), Some(Target::App(app)));
            }
            assert_eq!(hit(&rects, 1.0, 100.0 * scale), None);
        }
    }
}
