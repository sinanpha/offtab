//! Pure layout geometry for the tab strip, hit testing and window-frame zones.
//! No Win32 types here: coordinates are plain `i32` pixels, DPI-scaled on demand.

pub const STRIP_HEIGHT_DIP: i32 = 34;
pub const TAB_MIN_W_DIP: i32 = 84;
pub const TAB_MAX_W_DIP: i32 = 240;
pub const BUTTON_W_DIP: i32 = 46;
/// Width of the `<` and `>` overflow scroll buttons shown only when tabs overflow.
pub const SCROLL_BTN_W_DIP: i32 = 28;
pub const RESIZE_EDGE_DIP: i32 = 8;
/// Side/bottom frame the group draws around a restored document: none. Office documents keep
/// their own `WS_THICKFRAME`, so Windows' invisible resize borders of the document already resize
/// it on the left, right and bottom (the strip follows), and a painted band there only showed
/// up as a dark or stale light outline around the document.
pub const FRAME_BORDER_DIP: i32 = 0;
/// Width of the close (x) button inside a tab, at the tab's right end.
pub const TAB_CLOSE_W_DIP: i32 = 28;
/// Vertical drag distance above the tab strip that triggers Chrome-style tear-off detach.
pub const TEAR_OFF_TOP_DIP: i32 = 24;
/// Vertical drag distance below the tab strip that triggers Chrome-style tear-off detach.
pub const TEAR_OFF_BOTTOM_DIP: i32 = 28;

#[derive(Clone, Copy, PartialEq, Eq, Default, Debug, serde::Serialize, serde::Deserialize)]
pub struct Rect {
    pub left: i32,
    pub top: i32,
    pub right: i32,
    pub bottom: i32,
}

impl Rect {
    pub fn width(&self) -> i32 {
        self.right - self.left
    }

    pub fn height(&self) -> i32 {
        self.bottom - self.top
    }
}

/// What the user hit inside the tab strip.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum Hit {
    Tab(usize),
    TabClose(usize),
    ScrollLeft,
    ScrollRight,
    NewTab,
    Minimize,
    Maximize,
    CloseGroup,
    Caption,
    Nothing,
}

/// Computed horizontal geometry for the tab strip (both non-overflow and scrollable overflow).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct StripLayout {
    /// Pixel x where the visible tab viewport begins (`0` when fitting, `scroll_btn_w` when overflowing).
    pub tabs_left: i32,
    /// Pixel x where the visible tab viewport ends.
    pub tabs_right: i32,
    /// Pixel width of each tab slot.
    pub tab_w: i32,
    /// Whether tabs overflow the available width and `<` / `>` scroll buttons are shown.
    pub overflowing: bool,
    /// Pixel x of the `<` scroll button (valid when `overflowing`).
    pub scroll_left_x: i32,
    /// Pixel x of the `>` scroll button (valid when `overflowing`).
    pub scroll_right_x: i32,
    /// Pixel width of each scroll button (`0` when not `overflowing`).
    pub scroll_btn_w: i32,
    /// Pixel x of the `+` NewTab button.
    pub plus_left: i32,
    /// Clamped horizontal scroll offset in pixels (`0..=max_scroll`).
    pub scroll_x: i32,
    /// Maximum valid horizontal scroll offset in pixels (`0` when not `overflowing`).
    pub max_scroll: i32,
}

/// Which part of the window frame Windows should treat a point as.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum NcZone {
    Left,
    Right,
    Top,
    Bottom,
    TopLeft,
    TopRight,
    BottomLeft,
    BottomRight,
    Caption,
    Client,
}

/// Converts a DIP length to pixels at `dpi`, rounding down. A `dpi` of 0 (what
/// `GetDpiForWindow` returns for a dead window) is treated as 1, so no caller
/// can get a zero tab width and divide by it.
pub fn scale(dip: i32, dpi: u32) -> i32 {
    let px = dip * dpi.max(1) as i32 / 96;
    if dip > 0 {
        px.max(1)
    } else {
        px
    }
}

/// The document sits directly below the tab strip.
pub fn document_rect(group: Rect, dpi: u32) -> Rect {
    Rect {
        top: group.top + scale(STRIP_HEIGHT_DIP, dpi),
        ..group
    }
}

/// Document bounds sitting below the tab strip and inset by `border_px` on left/right/bottom
/// (0 when maximized so the document fills edge-to-edge; `scale(FRAME_BORDER_DIP, dpi)` when normal).
pub fn document_rect_with_border(group: Rect, dpi: u32, border_px: i32) -> Rect {
    let b = border_px.max(0);
    let left = group.left + b;
    let right = (group.right - b).max(left);
    let bottom = (group.bottom - b).max(group.top);
    let top = (group.top + scale(STRIP_HEIGHT_DIP, dpi)).min(bottom);
    Rect {
        left,
        top,
        right,
        bottom,
    }
}

/// The group rect whose `document_rect_with_border` is exactly `doc`: the strip sits right
/// above the document and the border wraps its other three sides. Used when the user moves or
/// resizes the Office document itself, so the tab strip follows it.
pub fn group_rect_around_document(doc: Rect, dpi: u32, border_px: i32) -> Rect {
    let b = border_px.max(0);
    Rect {
        left: doc.left - b,
        top: doc.top - scale(STRIP_HEIGHT_DIP, dpi),
        right: doc.right + b,
        bottom: doc.bottom + b,
    }
}

/// Invisible resize borders Windows keeps around a window with `WS_THICKFRAME`: how far the
/// window rect reaches past what is drawn (DWM's extended frame bounds) on each side.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
pub struct Insets {
    pub left: i32,
    pub top: i32,
    pub right: i32,
    pub bottom: i32,
}

/// Largest invisible border believed: anything wider is a bogus reading (off-screen, mid-move).
const MAX_INSET_PX: i32 = 48;

/// The insets between a window rect and its visible bounds, or `None` when the visible
/// bounds are not inside the window rect or a side exceeds `MAX_INSET_PX`.
pub fn insets_between(window: Rect, visible: Rect) -> Option<Insets> {
    let i = Insets {
        left: visible.left - window.left,
        top: visible.top - window.top,
        right: window.right - visible.right,
        bottom: window.bottom - visible.bottom,
    };
    let ok = |v: i32| (0..=MAX_INSET_PX).contains(&v);
    (ok(i.left) && ok(i.top) && ok(i.right) && ok(i.bottom)).then_some(i)
}

/// The window rect whose visible bounds are `visible`.
pub fn expand_by(visible: Rect, i: Insets) -> Rect {
    Rect {
        left: visible.left - i.left,
        top: visible.top - i.top,
        right: visible.right + i.right,
        bottom: visible.bottom + i.bottom,
    }
}

/// The visible bounds of a window whose window rect is `window`.
pub fn shrink_by(window: Rect, i: Insets) -> Rect {
    Rect {
        left: window.left + i.left,
        top: window.top + i.top,
        right: window.right - i.right,
        bottom: window.bottom - i.bottom,
    }
}

/// Computes full horizontal strip geometry including optional `<` / `>` scroll buttons
/// when tabs overflow `strip_w - 4 * BUTTON_W_DIP`.
pub fn strip_layout(strip_w: i32, tab_count: usize, dpi: u32, scroll_x: i32) -> StripLayout {
    let btn = scale(BUTTON_W_DIP, dpi);
    let max_tabs_area = (strip_w - 4 * btn).max(0);
    let min_tw = scale(TAB_MIN_W_DIP, dpi).max(1);
    let max_tw = scale(TAB_MAX_W_DIP, dpi).max(min_tw);
    let n = i32::try_from(tab_count).unwrap_or(i32::MAX);
    let overflowing = n > 0 && min_tw.saturating_mul(n) > max_tabs_area;

    if !overflowing {
        let tab_w = if n == 0 {
            max_tw
        } else {
            (max_tabs_area / n).clamp(min_tw, max_tw)
        };
        let tabs_right = tab_w.saturating_mul(n).min(max_tabs_area);
        return StripLayout {
            tabs_left: 0,
            tabs_right,
            tab_w,
            overflowing: false,
            scroll_left_x: 0,
            scroll_right_x: 0,
            scroll_btn_w: 0,
            plus_left: tabs_right,
            scroll_x: 0,
            max_scroll: 0,
        };
    }

    let scroll_btn_w = scale(SCROLL_BTN_W_DIP, dpi);
    let plus_left = max_tabs_area;
    let scroll_left_x = 0;
    let scroll_right_x = (plus_left - scroll_btn_w).max(scroll_btn_w);
    let tabs_left = scroll_btn_w.min(scroll_right_x);
    let tabs_right = scroll_right_x;
    let tab_w = min_tw;
    let viewport_w = (tabs_right - tabs_left).max(0);
    let max_scroll = (tab_w.saturating_mul(n) - viewport_w).max(0);
    let clamped_scroll = scroll_x.clamp(0, max_scroll);

    StripLayout {
        tabs_left,
        tabs_right,
        tab_w,
        overflowing: true,
        scroll_left_x,
        scroll_right_x,
        scroll_btn_w,
        plus_left,
        scroll_x: clamped_scroll,
        max_scroll,
    }
}

/// Adjusts `scroll_x` minimally so `tab_index` is fully visible inside the tab viewport.
pub fn ensure_tab_visible(
    strip_w: i32,
    tab_count: usize,
    dpi: u32,
    scroll_x: i32,
    tab_index: usize,
) -> i32 {
    let sl = strip_layout(strip_w, tab_count, dpi, scroll_x);
    if !sl.overflowing || tab_index >= tab_count {
        return 0;
    }
    let tab_start = (tab_index as i32).saturating_mul(sl.tab_w);
    let tab_end = tab_start.saturating_add(sl.tab_w);
    let viewport_w = (sl.tabs_right - sl.tabs_left).max(1);
    if tab_start < sl.scroll_x {
        tab_start.clamp(0, sl.max_scroll)
    } else if tab_end > sl.scroll_x + viewport_w {
        (tab_end - viewport_w).clamp(0, sl.max_scroll)
    } else {
        sl.scroll_x
    }
}

/// Width of one tab. The three window buttons and the `+` button are reserved
/// on the right, so tabs never sit under them.
pub fn tab_width(strip_w: i32, tab_count: usize, dpi: u32) -> i32 {
    strip_layout(strip_w, tab_count, dpi, 0).tab_w
}

/// Maps a point in the tab strip to the control under it, accounting for horizontal scroll
/// (`scroll_x`). Checks run in this order: window buttons (right to left), `+`, scroll
/// buttons (`<`/`>` when overflowing), then tabs inside `[tabs_left, tabs_right)`.
pub fn hit_test_scrolled(
    strip_w: i32,
    tab_count: usize,
    dpi: u32,
    scroll_x: i32,
    x: i32,
    y: i32,
) -> Hit {
    if x < 0 || x >= strip_w || y < 0 || y >= scale(STRIP_HEIGHT_DIP, dpi) {
        return Hit::Nothing;
    }

    // Window buttons, rightmost first.
    let btn = scale(BUTTON_W_DIP, dpi);
    if x >= strip_w - btn {
        return Hit::CloseGroup;
    }
    if x >= strip_w - 2 * btn {
        return Hit::Maximize;
    }
    if x >= strip_w - 3 * btn {
        return Hit::Minimize;
    }

    let sl = strip_layout(strip_w, tab_count, dpi, scroll_x);

    // `+` sits right after the last tab (or after `>` when overflowing), never past window buttons.
    if x >= sl.plus_left && x < sl.plus_left + btn {
        return Hit::NewTab;
    }

    if sl.overflowing {
        if x >= sl.scroll_left_x && x < sl.scroll_left_x + sl.scroll_btn_w {
            return Hit::ScrollLeft;
        }
        if x >= sl.scroll_right_x && x < sl.scroll_right_x + sl.scroll_btn_w {
            return Hit::ScrollRight;
        }
    }

    // Tabs clipped strictly inside `[tabs_left, tabs_right)`.
    let n = i32::try_from(tab_count).unwrap_or(i32::MAX);
    if x >= sl.tabs_left && x < sl.tabs_right {
        let rel_x = (x - sl.tabs_left).saturating_add(sl.scroll_x);
        let index = rel_x / sl.tab_w;
        if index >= 0 && index < n {
            let local = rel_x - index * sl.tab_w;
            let close_w = scale(TAB_CLOSE_W_DIP, dpi);
            let index = index as usize;
            return if local >= sl.tab_w - close_w {
                Hit::TabClose(index)
            } else {
                Hit::Tab(index)
            };
        }
    }

    Hit::Caption
}

/// Maps a point in an unscrolled tab strip (`scroll_x = 0`) to the control under it.
pub fn hit_test(strip_w: i32, tab_count: usize, dpi: u32, x: i32, y: i32) -> Hit {
    hit_test_scrolled(strip_w, tab_count, dpi, 0, x, y)
}

/// Pulls `group` back onto a monitor. The monitor with the largest overlap is
/// used; with no overlap, the first one. Size is kept, unless the group is
/// larger than that monitor, in which case it is shrunk to fit.
pub fn clamp_to_monitors(group: Rect, monitors: &[Rect]) -> Rect {
    let Some(&first) = monitors.first() else {
        return group;
    };

    let mut best = first;
    let mut best_area = 0i64;
    for &m in monitors {
        let w = (group.right.min(m.right) - group.left.max(m.left)).max(0) as i64;
        let h = (group.bottom.min(m.bottom) - group.top.max(m.top)).max(0) as i64;
        if w * h > best_area {
            best_area = w * h;
            best = m;
        }
    }

    let w = group.width().min(best.width());
    let h = group.height().min(best.height());
    let left = group.left.clamp(best.left, best.right - w);
    let top = group.top.clamp(best.top, best.bottom - h);
    Rect {
        left,
        top,
        right: left + w,
        bottom: top + h,
    }
}

/// How much of a dropped group's tab strip stays on screen horizontally, so it can be grabbed.
pub const REACHABLE_STRIP_DIP: i32 = 120;

/// Where a group let go at the end of a drag settles: right where it was dropped, even when it
/// hangs past a screen edge or spans two monitors (as Windows lets any window do). It only moves
/// when its tab strip would be out of reach: the strip is kept between the top and the bottom of
/// the work area it is most on, with at least `REACHABLE_STRIP_DIP` of it on that monitor. The
/// size never changes. `monitors` are work areas.
pub fn keep_strip_reachable(group: Rect, monitors: &[Rect], dpi: u32) -> Rect {
    let strip_h = scale(STRIP_HEIGHT_DIP, dpi).min(group.height());
    let strip = Rect {
        bottom: group.top + strip_h,
        ..group
    };
    let overlap = |r: Rect, m: Rect| -> i64 {
        let w = (r.right.min(m.right) - r.left.max(m.left)).max(0) as i64;
        let h = (r.bottom.min(m.bottom) - r.top.max(m.top)).max(0) as i64;
        w * h
    };
    let most_on = |r: Rect| {
        monitors
            .iter()
            .copied()
            .map(|m| (overlap(r, m), m))
            .filter(|&(a, _)| a > 0)
            .max_by_key(|&(a, _)| a)
            .map(|(_, m)| m)
    };
    let Some(m) = most_on(strip)
        .or_else(|| most_on(group))
        .or_else(|| monitors.first().copied())
    else {
        return group;
    };

    let w = group.width();
    let keep = scale(REACHABLE_STRIP_DIP, dpi).min(w).min(m.width());
    let left = group.left.clamp(m.left - (w - keep), m.right - keep);
    let top = group.top.clamp(m.top, (m.bottom - strip_h).max(m.top));
    Rect {
        left,
        top,
        right: left + w,
        bottom: top + group.height(),
    }
}

/// Classifies a point on the window frame for `WM_NCHITTEST`. Edges and corners
/// are checked first, then the caption strip, then the client area.
pub fn nc_hit(frame: Rect, x: i32, y: i32, dpi: u32) -> NcZone {
    let e = scale(RESIZE_EDGE_DIP, dpi);
    let left = x < frame.left + e;
    let right = x >= frame.right - e;
    let top = y < frame.top + e;
    let bottom = y >= frame.bottom - e;

    match (top, bottom, left, right) {
        (true, _, true, _) => NcZone::TopLeft,
        (true, _, _, true) => NcZone::TopRight,
        (_, true, true, _) => NcZone::BottomLeft,
        (_, true, _, true) => NcZone::BottomRight,
        (_, _, true, _) => NcZone::Left,
        (_, _, _, true) => NcZone::Right,
        (true, _, _, _) => NcZone::Top,
        (_, true, _, _) => NcZone::Bottom,
        _ if y < frame.top + scale(STRIP_HEIGHT_DIP, dpi) => NcZone::Caption,
        _ => NcZone::Client,
    }
}

/// Returns `true` when a tab drag's client-space `y` has exited the strip corridor far
/// enough vertically to tear off into a standalone floating window (Chrome-style detach).
pub fn is_tear_off_y(y: i32, dpi: u32) -> bool {
    let strip_h = scale(STRIP_HEIGHT_DIP, dpi);
    y < -scale(TEAR_OFF_TOP_DIP, dpi) || y > strip_h + scale(TEAR_OFF_BOTTOM_DIP, dpi)
}

/// Maps a client-space horizontal cursor position `x` on the tab strip to the nearest
/// tab insertion boundary in `0..=tab_count` for drag-to-reattach drop indicators.
pub fn drop_insert_slot(strip_w: i32, tab_count: usize, dpi: u32, scroll_x: i32, x: i32) -> usize {
    if tab_count == 0 {
        return 0;
    }
    let sl = strip_layout(strip_w, tab_count, dpi, scroll_x);
    let tw = sl.tab_w.max(1);
    let rel_x = (x - sl.tabs_left).saturating_add(sl.scroll_x);
    let slot = (rel_x.saturating_add(tw / 2)).max(0) / tw;
    (slot as usize).min(tab_count)
}

/// Computes a floating window `Rect` and `(grab_x, grab_y)` title-bar offset when a tab
/// tears off at `(cursor_x, cursor_y)` on `monitor`.
/// Uses `original_rect`'s size when it is a sensible floating size (smaller than 92% of the
/// monitor); otherwise defaults to 78% × 80% of the monitor work area.
pub fn detached_window_rect(
    cursor_x: i32,
    cursor_y: i32,
    original_rect: Rect,
    monitor: Rect,
    dpi: u32,
) -> (Rect, i32, i32) {
    let mon_w = monitor.width().max(400);
    let mon_h = monitor.height().max(300);
    let orig_w = original_rect.width();
    let orig_h = original_rect.height();
    let max_floating_w = mon_w * 92 / 100;
    let max_floating_h = mon_h * 92 / 100;

    let (w, h) =
        if orig_w >= 600 && orig_h >= 400 && (orig_w < max_floating_w || orig_h < max_floating_h) {
            (orig_w.min(mon_w), orig_h.min(mon_h))
        } else {
            let min_w = 640.min(mon_w);
            let min_h = 440.min(mon_h);
            (
                (mon_w * 78 / 100).clamp(min_w, mon_w),
                (mon_h * 80 / 100).clamp(min_h, mon_h),
            )
        };

    let half_w = w / 2;
    let grab_x = half_w.clamp(
        scale(80, dpi).min(half_w),
        (w - scale(140, dpi)).max(half_w),
    );
    let grab_y = scale(18, dpi).min((h / 4).max(1));

    let left = cursor_x - grab_x;
    let top = (cursor_y - grab_y).max(monitor.top);
    let rect = Rect {
        left,
        top,
        right: left + w,
        bottom: top + h,
    };
    (rect, cursor_x - rect.left, cursor_y - rect.top)
}

/// The tab strip a dragged group is dropped on, and the insertion slot there. `strips` lists
/// each candidate group's frame as (group, client rect on screen, tab count, scroll offset),
/// nearest in z-order first; the first strip whose drop corridor (from 16 DIP above the strip
/// to 20 DIP below it) holds `(x, y)` wins. The dragged group `exclude` is never a target.
pub fn drop_target<K: Copy + PartialEq>(
    strips: &[(K, Rect, usize, i32)],
    exclude: K,
    x: i32,
    y: i32,
    dpi: u32,
) -> Option<(K, usize)> {
    let above = scale(16, dpi);
    let below = scale(STRIP_HEIGHT_DIP + 20, dpi);
    strips
        .iter()
        .filter(|&&(gid, ..)| gid != exclude)
        .find(|&&(_, r, ..)| x >= r.left && x < r.right && y >= r.top - above && y <= r.top + below)
        .map(|&(gid, r, count, scroll_x)| {
            (
                gid,
                drop_insert_slot(r.width(), count, dpi, scroll_x, x - r.left),
            )
        })
}

/// Strip position after `current` when cycling with Ctrl+Tab (`forward`) or Ctrl+Shift+Tab,
/// wrapping around like Chrome. `None` when there is nothing to switch to.
pub fn cycle_index(len: usize, current: usize, forward: bool) -> Option<usize> {
    if len < 2 || current >= len {
        return None;
    }
    Some(if forward {
        (current + 1) % len
    } else {
        (current + len - 1) % len
    })
}

/// Time for a sliding tab to cover half of its remaining distance.
pub const TAB_SLIDE_HALF_LIFE_MS: f32 = 24.0;

/// Chrome-style sliding tabs: how far (in px) each strip position is drawn from its slot.
///
/// When the dragged tab passes a neighbour, that neighbour jumps to its new slot in the
/// model but is drawn where it was and glides the rest of the way; the dragged tab itself
/// follows the cursor and glides into its slot when released.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct TabSlide {
    offsets: Vec<f32>,
}

impl TabSlide {
    /// Matches the number of tabs; a different count drops every animation in flight.
    pub fn sync_len(&mut self, len: usize) {
        if self.offsets.len() != len {
            self.offsets = vec![0.0; len];
        }
    }

    /// The tab at `from` moved to `to`; the tabs in between shifted one slot (`tab_w` px).
    pub fn on_reorder(&mut self, from: usize, to: usize, tab_w: i32) {
        let len = self.offsets.len();
        if from >= len || to >= len || from == to {
            return;
        }
        let moved = self.offsets.remove(from);
        self.offsets.insert(to, moved);
        let w = tab_w as f32;
        if to > from {
            for o in &mut self.offsets[from..to] {
                *o += w;
            }
        } else {
            for o in &mut self.offsets[to + 1..=from] {
                *o -= w;
            }
        }
    }

    pub fn set(&mut self, index: usize, px: f32) {
        if let Some(o) = self.offsets.get_mut(index) {
            *o = px;
        }
    }

    pub fn offset_px(&self, index: usize) -> i32 {
        self.offsets.get(index).map_or(0, |o| o.round() as i32)
    }

    pub fn offsets_px(&self) -> Vec<i32> {
        self.offsets.iter().map(|o| o.round() as i32).collect()
    }

    /// Moves every tab but `pinned` (the one under the cursor) `dt_ms` closer to its slot.
    /// Returns `true` while something still has to move.
    pub fn step(&mut self, dt_ms: f32, pinned: Option<usize>) -> bool {
        let keep = 0.5f32.powf(dt_ms.max(0.0) / TAB_SLIDE_HALF_LIFE_MS);
        let mut moving = false;
        for (i, o) in self.offsets.iter_mut().enumerate() {
            if Some(i) == pinned {
                continue;
            }
            *o *= keep;
            if o.abs() < 0.5 {
                *o = 0.0;
            } else {
                moving = true;
            }
        }
        moving
    }

    /// `true` when nothing but `pinned` is away from its slot.
    pub fn is_settled(&self, pinned: Option<usize>) -> bool {
        self.offsets
            .iter()
            .enumerate()
            .all(|(i, &o)| Some(i) == pinned || o == 0.0)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::GroupId;

    #[test]
    fn drop_target_picks_the_strip_under_the_cursor_and_skips_the_dragged_group() {
        let a = (GroupId(1), r(0, 0, 800, 600), 3, 0);
        let b = (GroupId(2), r(100, 100, 900, 700), 2, 0);
        // (150, 110) lies only in b's strip corridor.
        assert_eq!(
            drop_target(&[a, b], GroupId(9), 150, 110, 96),
            Some((GroupId(2), drop_insert_slot(800, 2, 96, 0, 50)))
        );
        // The dragged group itself is never a target.
        assert_eq!(drop_target(&[a, b], GroupId(2), 150, 110, 96), None);
        // Overlapping corridors: the first strip (nearest in z-order) wins.
        let c = (GroupId(3), r(0, 10, 800, 600), 1, 0);
        assert_eq!(
            drop_target(&[c, a], GroupId(9), 20, 20, 96).map(|t| t.0),
            Some(GroupId(3))
        );
        assert_eq!(
            drop_target(&[c, a], GroupId(3), 20, 20, 96).map(|t| t.0),
            Some(GroupId(1))
        );
    }

    #[test]
    fn drop_target_ignores_points_below_the_strip_corridor() {
        let a = [(GroupId(1), r(0, 100, 800, 600), 3, 0)];
        let x = 100;
        assert!(drop_target(&a, GroupId(9), x, 100 + STRIP_HEIGHT_DIP + 20, 96).is_some());
        assert!(drop_target(&a, GroupId(9), x, 100 + STRIP_HEIGHT_DIP + 21, 96).is_none());
        assert!(drop_target(&a, GroupId(9), x, 100 - 16, 96).is_some());
        assert!(drop_target(&a, GroupId(9), x, 100 - 17, 96).is_none());
        assert!(
            drop_target(&a, GroupId(9), 800, 110, 96).is_none(),
            "right edge excluded"
        );
    }

    #[test]
    fn cycle_index_wraps_both_ways() {
        assert_eq!(cycle_index(3, 0, true), Some(1));
        assert_eq!(cycle_index(3, 2, true), Some(0));
        assert_eq!(cycle_index(3, 0, false), Some(2));
        assert_eq!(cycle_index(3, 1, false), Some(0));
        assert_eq!(cycle_index(1, 0, true), None);
        assert_eq!(cycle_index(3, 5, true), None);
    }

    #[test]
    fn slide_reorder_right_keeps_passed_tabs_where_they_were_drawn() {
        let mut s = TabSlide::default();
        s.sync_len(4);
        // Tab 0 dragged to slot 2: tabs 1 and 2 now sit one slot left of where they were.
        s.on_reorder(0, 2, 100);
        assert_eq!(s.offsets_px(), vec![100, 100, 0, 0]);
    }

    #[test]
    fn slide_reorder_left_shifts_passed_tabs_back() {
        let mut s = TabSlide::default();
        s.sync_len(4);
        s.on_reorder(3, 1, 100);
        assert_eq!(s.offsets_px(), vec![0, 0, -100, -100]);
    }

    #[test]
    fn slide_reorder_carries_an_unfinished_animation_along() {
        let mut s = TabSlide::default();
        s.sync_len(3);
        s.set(2, 40.0);
        s.on_reorder(2, 0, 100);
        // The moved tab keeps its own offset; the passed ones gain a slot each.
        assert_eq!(s.offsets_px(), vec![40, -100, -100]);
    }

    #[test]
    fn slide_settles_in_about_120_ms_and_leaves_the_pinned_tab_alone() {
        let mut s = TabSlide::default();
        s.sync_len(3);
        s.on_reorder(0, 1, 200);
        s.set(1, 55.0);
        let mut t = 0.0;
        while s.step(16.0, Some(1)) {
            t += 16.0;
            assert!(t < 400.0, "never settled");
        }
        assert!(t <= 200.0, "took {t} ms");
        assert_eq!(s.offset_px(0), 0);
        assert_eq!(s.offset_px(1), 55);
        assert!(s.is_settled(Some(1)));
        assert!(!s.is_settled(None));
    }

    #[test]
    fn slide_resets_when_the_tab_count_changes() {
        let mut s = TabSlide::default();
        s.sync_len(2);
        s.set(0, 30.0);
        s.sync_len(2);
        assert_eq!(s.offset_px(0), 30);
        s.sync_len(3);
        assert_eq!(s.offsets_px(), vec![0, 0, 0]);
    }

    fn r(left: i32, top: i32, right: i32, bottom: i32) -> Rect {
        Rect {
            left,
            top,
            right,
            bottom,
        }
    }

    #[test]
    fn insets_between_measures_office_resize_borders() {
        // Measured on Excel at 200%: 11 px invisible border left, right and bottom, none on top.
        let i = insets_between(r(0, 124, 2880, 1704), r(11, 124, 2869, 1693));
        assert_eq!(
            i,
            Some(Insets {
                left: 11,
                top: 0,
                right: 11,
                bottom: 11
            })
        );
    }

    #[test]
    fn insets_between_rejects_bogus_readings() {
        // Visible bounds outside the window rect.
        assert_eq!(insets_between(r(0, 0, 100, 100), r(-5, 0, 100, 100)), None);
        // Far too wide to be a resize border.
        assert_eq!(
            insets_between(r(0, 0, 1000, 1000), r(200, 0, 800, 1000)),
            None
        );
    }

    #[test]
    fn expand_and_shrink_are_inverse() {
        let i = Insets {
            left: 11,
            top: 0,
            right: 11,
            bottom: 11,
        };
        let visible = r(0, 124, 2880, 1704);
        let window = expand_by(visible, i);
        assert_eq!(window, r(-11, 124, 2891, 1715));
        assert_eq!(shrink_by(window, i), visible);
    }

    #[test]
    fn document_rect_sits_under_the_strip() {
        let g = Rect {
            left: 100,
            top: 200,
            right: 1100,
            bottom: 900,
        };
        let d = document_rect(g, 96);
        assert_eq!(
            d,
            Rect {
                left: 100,
                top: 234,
                right: 1100,
                bottom: 900
            }
        );
    }

    #[test]
    fn document_rect_scales_with_dpi() {
        let g = Rect {
            left: 0,
            top: 0,
            right: 1000,
            bottom: 1000,
        };
        assert_eq!(document_rect(g, 192).top, 68); // 34 dip * 2
    }

    #[test]
    fn document_rect_with_border_zero_matches_document_rect() {
        let g = Rect {
            left: 0,
            top: 56,
            right: 2880,
            bottom: 1704,
        };
        assert_eq!(document_rect_with_border(g, 192, 0), document_rect(g, 192));
    }

    #[test]
    fn document_rect_with_border_insets_left_right_and_bottom() {
        let g = Rect {
            left: 100,
            top: 50,
            right: 1100,
            bottom: 750,
        };
        let d = document_rect_with_border(g, 96, 5);
        assert_eq!(
            d,
            Rect {
                left: 105,
                top: 84,
                right: 1095,
                bottom: 745,
            }
        );
    }

    #[test]
    fn a_restored_document_sits_flush_with_the_group_edges() {
        let group = Rect {
            left: 3322,
            top: 256,
            right: 4216,
            bottom: 790,
        };
        for dpi in [96, 120, 192] {
            let border = scale(FRAME_BORDER_DIP, dpi);
            let doc = document_rect_with_border(group, dpi, border);
            assert_eq!(
                (doc.left, doc.right, doc.bottom),
                (group.left, group.right, group.bottom)
            );
            assert_eq!(doc.top, group.top + scale(STRIP_HEIGHT_DIP, dpi));
            assert_eq!(group_rect_around_document(doc, dpi, border), group);
        }
    }

    #[test]
    fn group_rect_around_document_inverts_document_rect_with_border() {
        let doc = Rect {
            left: 10,
            top: 124,
            right: 2870,
            bottom: 1626,
        };
        for (dpi, border) in [(96, 5), (192, 10), (144, 0)] {
            let g = group_rect_around_document(doc, dpi, border);
            assert_eq!(document_rect_with_border(g, dpi, border), doc);
        }
        // Measured on the 200% machine: strip 68 px, border 10 px.
        assert_eq!(
            group_rect_around_document(doc, 192, 10),
            Rect {
                left: 0,
                top: 56,
                right: 2880,
                bottom: 1636,
            }
        );
    }

    #[test]
    fn tabs_shrink_to_fit_but_not_below_minimum() {
        assert_eq!(tab_width(1000, 2, 96), 240); // thua cho -> rong toi da
        assert_eq!(tab_width(1000, 20, 96), TAB_MIN_W_DIP); // chat -> dung toi thieu, cho tran
    }

    #[test]
    fn hit_test_finds_tab_close_before_tab() {
        // bam gan mep phai cua tab 0 = nut dong cua tab 0, khong phai chon tab 0
        let w = tab_width(1000, 3, 96);
        assert_eq!(hit_test(1000, 3, 96, w - 10, 17), Hit::TabClose(0));
        assert_eq!(hit_test(1000, 3, 96, 20, 17), Hit::Tab(0));
    }

    #[test]
    fn hit_test_finds_window_buttons_on_the_right() {
        assert_eq!(hit_test(1000, 3, 96, 1000 - 20, 17), Hit::CloseGroup);
        assert_eq!(hit_test(1000, 3, 96, 1000 - 66, 17), Hit::Maximize);
        assert_eq!(hit_test(1000, 3, 96, 1000 - 112, 17), Hit::Minimize);
    }

    #[test]
    fn hit_test_empty_area_is_caption_so_the_group_can_be_dragged() {
        assert_eq!(hit_test(1000, 1, 96, 500, 17), Hit::Caption);
    }

    // Review Focus #4
    #[test]
    fn clamp_pulls_a_group_back_from_an_unplugged_monitor() {
        let only = Rect {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1080,
        };
        let orphaned = Rect {
            left: 2400,
            top: 100,
            right: 3400,
            bottom: 800,
        };
        let c = clamp_to_monitors(orphaned, &[only]);
        assert!(c.left >= only.left && c.right <= only.right);
        assert_eq!(c.width(), orphaned.width()); // giu nguyen kich thuoc, chi doi vi tri
    }

    fn work_area() -> Rect {
        Rect {
            left: 0,
            top: 0,
            right: 2880,
            bottom: 1704,
        }
    }

    #[test]
    fn a_dropped_group_hanging_past_the_screen_edge_stays_where_it_was_let_go() {
        // Torn off at (1198, 514) on the 200% laptop: the group runs past the right and the
        // bottom of the work area, but its strip is on screen.
        let g = Rect {
            left: 1100,
            top: 480,
            right: 3346,
            bottom: 1866,
        };
        assert_eq!(keep_strip_reachable(g, &[work_area()], 192), g);
    }

    #[test]
    fn a_dropped_group_spanning_two_monitors_stays_put() {
        let m2 = Rect {
            left: 2880,
            top: 0,
            right: 4980,
            bottom: 1272,
        };
        let g = Rect {
            left: 2000,
            top: 200,
            right: 3800,
            bottom: 1100,
        };
        assert_eq!(keep_strip_reachable(g, &[work_area(), m2], 192), g);
    }

    #[test]
    fn a_dropped_strip_above_or_below_the_work_area_comes_back_within_reach() {
        let strip_h = scale(STRIP_HEIGHT_DIP, 192);
        let above = Rect {
            left: 100,
            top: -40,
            right: 1100,
            bottom: 760,
        };
        let r = keep_strip_reachable(above, &[work_area()], 192);
        assert_eq!((r.left, r.top, r.width(), r.height()), (100, 0, 1000, 800));

        let below = Rect {
            left: 100,
            top: 1690,
            right: 1100,
            bottom: 2490,
        };
        let r = keep_strip_reachable(below, &[work_area()], 192);
        assert_eq!(
            (r.left, r.top, r.width(), r.height()),
            (100, 1704 - strip_h, 1000, 800)
        );
    }

    #[test]
    fn a_dropped_strip_almost_off_the_side_keeps_a_grabbable_piece_on_screen() {
        let keep = scale(REACHABLE_STRIP_DIP, 192);
        let right = Rect {
            left: 2860,
            top: 300,
            right: 3860,
            bottom: 1100,
        };
        let r = keep_strip_reachable(right, &[work_area()], 192);
        assert_eq!((r.left, r.top, r.width()), (2880 - keep, 300, 1000));

        let left = Rect {
            left: -990,
            top: 300,
            right: 10,
            bottom: 1100,
        };
        let r = keep_strip_reachable(left, &[work_area()], 192);
        assert_eq!((r.right, r.top, r.width()), (keep, 300, 1000));
    }

    #[test]
    fn a_dropped_group_off_every_monitor_comes_back_onto_one() {
        let lost = Rect {
            left: 6000,
            top: 3000,
            right: 7000,
            bottom: 3800,
        };
        let r = keep_strip_reachable(lost, &[work_area()], 192);
        assert!(r.top >= 0 && r.top + scale(STRIP_HEIGHT_DIP, 192) <= 1704);
        assert!(r.left < 2880 && r.right > 0);
        assert_eq!((r.width(), r.height()), (1000, 800));
    }

    #[test]
    fn clamp_leaves_a_visible_group_alone() {
        let m = Rect {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1080,
        };
        let g = Rect {
            left: 100,
            top: 100,
            right: 900,
            bottom: 700,
        };
        assert_eq!(clamp_to_monitors(g, &[m]), g);
    }

    #[test]
    fn nc_hit_finds_edges_and_corners() {
        let f = Rect {
            left: 0,
            top: 0,
            right: 1000,
            bottom: 600,
        };
        assert_eq!(nc_hit(f, 2, 300, 96), NcZone::Left);
        assert_eq!(nc_hit(f, 998, 300, 96), NcZone::Right);
        assert_eq!(nc_hit(f, 500, 598, 96), NcZone::Bottom);
        assert_eq!(nc_hit(f, 2, 2, 96), NcZone::TopLeft);
        assert_eq!(nc_hit(f, 998, 598, 96), NcZone::BottomRight);
    }

    #[test]
    fn nc_hit_inside_the_strip_is_caption_so_windows_handles_drag_and_snap() {
        let f = Rect {
            left: 0,
            top: 0,
            right: 1000,
            bottom: 600,
        };
        assert_eq!(nc_hit(f, 500, 17, 96), NcZone::Caption);
    }

    #[test]
    fn nc_hit_resize_edge_scales_with_dpi() {
        let f = Rect {
            left: 0,
            top: 0,
            right: 1000,
            bottom: 600,
        };
        // o 192 dpi mep rong 16px, nen x=12 van la mep
        assert_eq!(nc_hit(f, 12, 300, 192), NcZone::Left);
        assert_eq!(nc_hit(f, 12, 300, 96), NcZone::Client);
    }

    #[test]
    fn nc_hit_names_every_edge_and_corner() {
        let f = Rect {
            left: 0,
            top: 0,
            right: 1000,
            bottom: 600,
        };
        assert_eq!(nc_hit(f, 500, 2, 96), NcZone::Top);
        assert_eq!(nc_hit(f, 998, 2, 96), NcZone::TopRight);
        assert_eq!(nc_hit(f, 2, 598, 96), NcZone::BottomLeft);
    }

    #[test]
    fn tab_width_reserves_the_button_area() {
        // co duho: 816 / 4 = 204; khong du tru: 1000 / 4 = 250 -> 240
        assert_eq!(tab_width(1000, 4, 96), 204);
    }

    #[test]
    fn new_tab_button_sits_right_of_the_last_tab() {
        // 3 tab x 240 = 720 -> nut + o [720, 766)
        assert_eq!(hit_test(1000, 3, 96, 720, 17), Hit::NewTab);
        assert_eq!(hit_test(1000, 3, 96, 765, 17), Hit::NewTab);
        assert_eq!(hit_test(1000, 3, 96, 766, 17), Hit::Caption);
    }

    #[test]
    fn new_tab_button_stays_clickable_when_tabs_overflow() {
        // 20 tab x 84 tran; nut `<` o [0, 28), `>` o [788, 816), `+` o [816, 862)
        assert_eq!(hit_test(1000, 20, 96, 10, 17), Hit::ScrollLeft);
        assert_eq!(hit_test(1000, 20, 96, 800, 17), Hit::ScrollRight);
        assert_eq!(hit_test(1000, 20, 96, 816, 17), Hit::NewTab);
        assert_eq!(hit_test(1000, 20, 96, 862, 17), Hit::Minimize);
        // Tab 0 starts right after `<` at x = 28..112
        assert_eq!(hit_test(1000, 20, 96, 40, 17), Hit::Tab(0));
        assert_eq!(hit_test(1000, 20, 96, 28 + 84 - 5, 17), Hit::TabClose(0));
    }

    #[test]
    fn overflow_scroll_reaches_trailing_tabs_and_auto_scrolls_active() {
        let sl = strip_layout(1000, 20, 96, 0);
        assert!(sl.overflowing);
        assert_eq!(sl.tabs_left, 28);
        assert_eq!(sl.tabs_right, 816 - 28);
        assert!(sl.max_scroll > 0);

        // Auto-scrolling to tab 19 scrolls to the right end so tab 19 is clickable
        let scroll_end = ensure_tab_visible(1000, 20, 96, 0, 19);
        assert_eq!(scroll_end, sl.max_scroll);
        assert_eq!(
            hit_test_scrolled(1000, 20, 96, scroll_end, sl.tabs_right - 40, 17),
            Hit::Tab(19)
        );
        assert_eq!(
            hit_test_scrolled(1000, 20, 96, scroll_end, sl.tabs_right - 5, 17),
            Hit::TabClose(19)
        );

        // Auto-scrolling back to tab 0 scrolls all the way left
        assert_eq!(ensure_tab_visible(1000, 20, 96, scroll_end, 0), 0);

        // Non-overflowing layout never shows scroll buttons or scrolls
        let fit = strip_layout(1000, 5, 96, 500);
        assert!(!fit.overflowing);
        assert_eq!(fit.scroll_x, 0);
        assert_eq!(fit.max_scroll, 0);
        assert_eq!(fit.scroll_btn_w, 0);
    }

    #[test]
    fn scale_never_collapses_a_positive_dip_to_zero() {
        // truoc khi sua: 120 * 0 / 96 = 0
        assert_eq!(scale(TAB_MIN_W_DIP, 0), 1);
    }

    #[test]
    fn tab_width_is_never_zero_so_hit_test_cannot_divide_by_zero() {
        // truoc khi sua: tab_width tra ve 0 o dpi 0
        assert!(tab_width(1000, 3, 0) >= 1);
    }

    #[test]
    fn clamp_picks_the_monitor_with_the_larger_overlap() {
        let m1 = Rect {
            left: 0,
            top: 0,
            right: 1000,
            bottom: 800,
        };
        let m2 = Rect {
            left: 1000,
            top: 0,
            right: 2000,
            bottom: 800,
        };
        // giao m1 100 px, giao m2 500 px -> dua vao m2
        let g = Rect {
            left: 900,
            top: 100,
            right: 1500,
            bottom: 500,
        };
        assert_eq!(
            clamp_to_monitors(g, &[m1, m2]),
            Rect {
                left: 1000,
                top: 100,
                right: 1600,
                bottom: 500
            }
        );
    }

    #[test]
    fn tear_off_y_respects_strip_corridor_and_dpi() {
        // At 96 DPI: strip_h = 34, top = -24, bottom = 34 + 28 = 62.
        assert!(!is_tear_off_y(0, 96));
        assert!(!is_tear_off_y(34, 96));
        assert!(!is_tear_off_y(-24, 96));
        assert!(!is_tear_off_y(62, 96));
        assert!(is_tear_off_y(-25, 96));
        assert!(is_tear_off_y(63, 96));

        // At 192 DPI (200%): strip_h = 68, top = -48, bottom = 68 + 56 = 124.
        assert!(!is_tear_off_y(124, 192));
        assert!(is_tear_off_y(125, 192));
        assert!(is_tear_off_y(-49, 192));
    }

    #[test]
    fn drop_insert_slot_snaps_to_nearest_boundary() {
        assert_eq!(drop_insert_slot(1000, 0, 96, 0, 50), 0);
        let tw = tab_width(1000, 3, 96); // 240
        assert_eq!(drop_insert_slot(1000, 3, 96, 0, 10), 0);
        assert_eq!(drop_insert_slot(1000, 3, 96, 0, tw - 10), 1);
        assert_eq!(drop_insert_slot(1000, 3, 96, 0, tw + 10), 1);
        assert_eq!(drop_insert_slot(1000, 3, 96, 0, tw * 2 + 20), 2);
        assert_eq!(drop_insert_slot(1000, 3, 96, 0, tw * 3 + 50), 3);
    }

    #[test]
    fn detached_window_rect_uses_floating_original_or_fallback_and_clamps_top() {
        let mon = Rect {
            left: 0,
            top: 40,
            right: 1920,
            bottom: 1080,
        };
        // Normal floating original rect is preserved in size.
        let floating = Rect {
            left: 100,
            top: 100,
            right: 1100,
            bottom: 800,
        };
        let (r, gx, gy) = detached_window_rect(800, 200, floating, mon, 96);
        assert_eq!(r.width(), 1000);
        assert_eq!(r.height(), 700);
        assert_eq!(r.left + gx, 800);
        assert_eq!(r.top + gy, 200);

        // Fullscreen/maximized original rect falls back to 78% x 80% floating window.
        let (r2, _, _) = detached_window_rect(960, 45, mon, mon, 96);
        assert_eq!(r2.width(), 1920 * 78 / 100);
        assert_eq!(r2.height(), 1040 * 80 / 100);
        // Top is clamped so title bar never escapes above monitor work area.
        assert_eq!(r2.top, mon.top);
    }
}
