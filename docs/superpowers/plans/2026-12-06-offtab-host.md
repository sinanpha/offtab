# OffTab — Host (mốc 0–3) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Dựng `offtab.exe` chạy độc lập: gom các cửa sổ Word/Excel/PowerPoint đang mở thành tab dưới một thanh tab cho mỗi ứng dụng, kèm nút thoát hiểm `--restore-all`.

**Architecture:** Hai crate trong một workspace. `offtab-core` chứa toàn bộ phần suy luận thuần tuý (mô hình tab, phép tính style, phép tính hình học, file trạng thái) và **không gọi Win32** — nên unit-test được. `offtab-host` là exe, bọc Win32 và nối hai thứ lại. Thanh tab là chủ hình học; cửa sổ Office bị bỏ caption rồi đặt khít bên dưới, **không bao giờ** `SetParent`, đổi owner, hay `AttachThreadInput`.

**Tech Stack:** Rust edition 2021, crate `windows` 0.62, Direct2D + DirectWrite cho phần vẽ (theo khuôn mẫu `D:\Code\windock`), `serde` + `serde_json` cho file trạng thái.

**Spec:** [`docs/design/2026-12-06-offtab-design.md`](../../design/2026-12-06-offtab-design.md)

## Phạm vi của kế hoạch này

Thiết kế có 7 mốc. Chúng là ba hệ con tách rời nhau được, mỗi hệ con tự chạy và tự kiểm thử được, nên chia làm ba kế hoạch:

| Kế hoạch | Mốc trong thiết kế | Sản phẩm chạy được |
|---|---|---|
| **Kế hoạch này** | 0–3 | `offtab.exe` chạy tay, tự dò cửa sổ Office, tab hoạt động đầy đủ cho cả ba app |
| Kế hoạch 2 | 4–5 | DLL add-in + named pipe: tự bật/tắt theo vòng đời Office, lấy `HWND` từ object model |
| Kế hoạch 3 | 6 | Trình cài đặt / gỡ cài đặt, hai bitness |

Viết kế hoạch 2 sau khi kế hoạch này chạy thật, vì mốc 1 là chỗ sớm nhất biết phần dán có dùng được không (thiết kế §12).

## Global Constraints

Áp dụng cho **mọi task**, không nhắc lại trong từng task:

- Rust, edition 2021, crate `windows` 0.62. Không C++, không .NET.
- **Không bao giờ** `SetParent` cửa sổ tài liệu Office.
- **Không bao giờ** đổi owner (`GWLP_HWNDPARENT`) của cửa sổ tài liệu Office.
- **Không bao giờ** `AttachThreadInput` giữa thread host và thread Office.
- **Không bao giờ** gửi `WM_DESTROY`, `TerminateProcess` hay bất cứ gì cưỡng bức tới cửa sổ Office. Đóng tab chỉ gửi `WM_CLOSE`.
- Phiên bản 1 **không đăng ký phím tắt nào**, không `RegisterHotKey`, không `WH_KEYBOARD_LL`.
- Host là per-monitor DPI aware v2 (`SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2)` ngay dòng đầu `main`).
- Class cửa sổ: Word `OpusApp`, Excel `XLMAIN`, PowerPoint `PPTFrameClass`.
- Style bị gỡ khi quản lý: `WS_CAPTION | WS_THICKFRAME | WS_MINIMIZEBOX | WS_MAXIMIZEBOX`; ex-style bị gỡ: `WS_EX_APPWINDOW | WS_EX_WINDOWEDGE | WS_EX_CLIENTEDGE`. **Giữ nguyên `WS_POPUP` và `WS_SYSMENU`.**
- `offtab-core` không được phụ thuộc crate `windows`. Kiểm bằng test ở Task 1.
- Build cả `x86_64-pc-windows-msvc` lẫn `i686-pc-windows-msvc` phải xanh (add-in ở kế hoạch 2 cần cả hai bitness).

**Quy tắc kiểm thử tay** (thiết kế §10 — chạy trên máy làm việc thật của tác giả):

1. `--restore-all` phải chạy được **trước** lần chạy thử đầu tiên (Task 3).
2. Chỉ dùng tài liệu bỏ đi. Trong lúc phát triển, host chỉ quản lý cửa sổ có đường dẫn nằm dưới `%LOCALAPPDATA%\OffTab\sandbox\` (cờ `--sandbox-only`, Task 8).
3. Hỏi người dùng trước mỗi lần cần đóng Word hoặc cần Word không còn tài liệu nào mở.

**Bảng kiểm tay** (thiết kế §12 — chạy sau Task 8, 9, 10, 11, 12, 13; viết kết quả vào `docs/kiem-thu/<task>.md`):

| # | Thao tác | Kỳ vọng |
|---|---|---|
| 1 | Ctrl+H | Hộp thoại Find and Replace hiện và dùng được |
| 2 | F12 | Save As hiện và lưu được thật |
| 3 | Ctrl+P | Backstage in hiện |
| 4 | Insert > Table > Insert Table | Hộp thoại hiện |
| 5 | Gõ tiếng Việt có dấu | Chữ vào đúng |
| 6 | Đóng tab khi tài liệu chưa lưu | Hỏi "Lưu thay đổi?" |
| 7 | `offtab.exe --restore-all` | Mọi cửa sổ Office về bình thường |

Mục 6 của thiết kế đã chứng minh kiểm hời hợt cho **dương tính giả**: hộp thoại không báo lỗi, nó im lặng xếp hàng rồi bung ra sau. Bảng kiểm phải bấm thật từng mục, không suy luận.

## Review Focus

Năm nhóm đầu vào mà spec ngụ ý nhưng dễ bị bỏ sót. Mỗi dòng đã có test gắn vào task sở hữu đoạn code đó:

1. **Cửa sổ Office biến mất ngoài tầm kiểm soát** (người dùng File > Close, hoặc Word crash): tab phải tự rời khỏi mô hình, không để lại `HWND` chết, và không được khôi phục style cho một handle đã hỏng. → test `remove_is_idempotent_for_an_unknown_hwnd` ở Task 5, nối dây và kiểm tay ở Task 11.
2. **Host chết khi đang quản lý**: lần chạy sau phải đọc bản ghi orphan và trả caption về cho những cửa sổ còn sót — và bản ghi phải được ghi **trước** khi đổi style, không phải sau. → Task 6 (test), Task 8 (thứ tự ghi).
3. **Một tài liệu mở nhiều cửa sổ** (Window > New Window): hai tab cùng đường dẫn, tiêu đề phải thêm hậu tố `:2`, hai tab độc lập, khoá là `HWND`. → Task 5.
4. **Rút màn hình hoặc đổi DPI** khi nhóm đang nằm trên màn hình đó: nhóm phải bị kéo về một màn hình còn nhìn thấy, không được nằm ngoài vùng hiển thị. → Task 4 (hàm clamp), Task 10 (nối vào `WM_DPICHANGED` / `WM_DISPLAYCHANGE`).
5. **Cửa sổ Office không phải tài liệu thật**: `OpusApp` ẩn nội bộ của Word, cửa sổ chính ẩn của Excel, và **cửa sổ Protected View** (chạy trong tiến trình sandbox integrity thấp — nhận vào tab là hỏng, vì tiến trình đó chết đi sống lại khi người dùng bấm "Enable Editing"). Không được nhận vào tab. → Task 8 (hàm lọc nằm trong core, có test).

---

### Task 1: Workspace và `AppKind`

**Files:**
- Create: `Cargo.toml` (workspace), `crates/offtab-core/Cargo.toml`, `crates/offtab-core/src/lib.rs`, `crates/offtab-core/src/app.rs`
- Create: `.gitignore`

**Interfaces:**
- Consumes: —
- Produces: `offtab_core::app::AppKind` (`Word`, `Excel`, `PowerPoint`), `AppKind::window_class(self) -> &'static str`, `AppKind::from_window_class(&str) -> Option<AppKind>`, `AppKind::display_name(self) -> &'static str`, `AppKind::ALL: [AppKind; 3]`

- [ ] **Step 1: `git init` và dựng workspace**

`Cargo.toml` gốc khai báo `[workspace]` với `members = ["crates/offtab-core"]` và `resolver = "2"`. `crates/offtab-core/Cargo.toml` **không có dependency nào** ngoài `serde` (thêm ở Task 6).

- [ ] **Step 2: Viết test thất bại**

```rust
// crates/offtab-core/src/app.rs
#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn window_class_maps_both_ways() {
        for app in AppKind::ALL {
            assert_eq!(AppKind::from_window_class(app.window_class()), Some(app));
        }
        assert_eq!(AppKind::Word.window_class(), "OpusApp");
        assert_eq!(AppKind::Excel.window_class(), "XLMAIN");
        assert_eq!(AppKind::PowerPoint.window_class(), "PPTFrameClass");
    }

    #[test]
    fn unknown_class_is_none() {
        assert_eq!(AppKind::from_window_class("Notepad"), None);
        assert_eq!(AppKind::from_window_class(""), None);
        assert_eq!(AppKind::from_window_class("opusapp"), None); // phân biệt hoa thường
    }
}
```

- [ ] **Step 3: Chạy test, xác nhận thất bại**

Run: `cargo test -p offtab-core`
Expected: FAIL — `AppKind` chưa tồn tại.

- [ ] **Step 4: Hiện thực `AppKind` trong `crates/offtab-core/src/app.rs`**

Enum dẫn xuất `Clone, Copy, PartialEq, Eq, Hash, Debug`. `display_name` trả `"Word"`, `"Excel"`, `"PowerPoint"`.

- [ ] **Step 5: Chạy test, xác nhận đạt**

Run: `cargo test -p offtab-core`
Expected: PASS, 2 test.

- [ ] **Step 6: Chốt ràng buộc "core không đụng Win32"**

Run: `cargo tree -p offtab-core | Select-String windows`
Expected: không có dòng nào. Ghi lệnh này vào `crates/offtab-core/README.md` như một quy tắc của crate.

- [ ] **Step 7: Commit**

```bash
git add -A
git commit -m "feat(core): workspace va AppKind voi anh xa class cua so"
```

---

### Task 2: Phép tính style

**Files:**
- Create: `crates/offtab-core/src/style.rs`
- Modify: `crates/offtab-core/src/lib.rs` (thêm `pub mod style;`)

**Interfaces:**
- Consumes: —
- Produces:
  - `offtab_core::style::WindowStyles { pub style: u32, pub ex_style: u32 }` (dẫn xuất `Clone, Copy, PartialEq, Eq, Debug`, và `serde::Serialize/Deserialize` sẽ thêm ở Task 6)
  - `style::managed(original: WindowStyles) -> WindowStyles`
  - `style::default_restored(current: WindowStyles) -> WindowStyles`
  - hằng số `WS_CAPTION`, `WS_THICKFRAME`, `WS_SYSMENU`, `WS_MINIMIZEBOX`, `WS_MAXIMIZEBOX`, `WS_POPUP`, `WS_EX_APPWINDOW`, `WS_EX_WINDOWEDGE`, `WS_EX_CLIENTEDGE` (`pub const u32`, khai báo tại chỗ để core không cần crate `windows`)

- [ ] **Step 1: Viết test thất bại**

```rust
#[cfg(test)]
mod tests {
    use super::*;

    fn typical_word_window() -> WindowStyles {
        WindowStyles {
            style: WS_POPUP | WS_CAPTION | WS_SYSMENU | WS_THICKFRAME
                 | WS_MINIMIZEBOX | WS_MAXIMIZEBOX | WS_CLIPCHILDREN,
            ex_style: WS_EX_WINDOWEDGE | WS_EX_APPWINDOW,
        }
    }

    #[test]
    fn managed_strips_exactly_the_four_style_bits() {
        let m = managed(typical_word_window());
        assert_eq!(m.style & WS_CAPTION, 0);
        assert_eq!(m.style & WS_THICKFRAME, 0);
        assert_eq!(m.style & WS_MINIMIZEBOX, 0);
        assert_eq!(m.style & WS_MAXIMIZEBOX, 0);
    }

    #[test]
    fn managed_keeps_popup_and_sysmenu() {
        // Spike do duoc: bo WS_POPUP hoac WS_SYSMENU la mo duong toi SetParent,
        // thu da giet huong A. Hai bit nay bat kha xam pham.
        let m = managed(typical_word_window());
        assert_ne!(m.style & WS_POPUP, 0);
        assert_ne!(m.style & WS_SYSMENU, 0);
    }

    #[test]
    fn managed_keeps_unrelated_bits() {
        let m = managed(typical_word_window());
        assert_ne!(m.style & WS_CLIPCHILDREN, 0);
    }

    #[test]
    fn managed_strips_the_three_ex_bits() {
        let m = managed(typical_word_window());
        assert_eq!(m.ex_style & WS_EX_APPWINDOW, 0);
        assert_eq!(m.ex_style & WS_EX_WINDOWEDGE, 0);
        assert_eq!(m.ex_style & WS_EX_CLIENTEDGE, 0);
    }

    #[test]
    fn managed_is_idempotent() {
        let once = managed(typical_word_window());
        assert_eq!(managed(once), once);
    }

    #[test]
    fn default_restored_adds_the_five_bits_back() {
        let m = managed(typical_word_window());
        let r = default_restored(m);
        for bit in [WS_CAPTION, WS_THICKFRAME, WS_SYSMENU, WS_MINIMIZEBOX, WS_MAXIMIZEBOX] {
            assert_ne!(r.style & bit, 0);
        }
    }
}
```

- [ ] **Step 2: Chạy test, xác nhận thất bại**

Run: `cargo test -p offtab-core style::`
Expected: FAIL — module chưa tồn tại.

- [ ] **Step 3: Hiện thực `style.rs`**

Giá trị hằng lấy từ `winuser.h`: `WS_CAPTION = 0x00C0_0000`, `WS_SYSMENU = 0x0008_0000`, `WS_THICKFRAME = 0x0004_0000`, `WS_MINIMIZEBOX = 0x0002_0000`, `WS_MAXIMIZEBOX = 0x0001_0000`, `WS_POPUP = 0x8000_0000`, `WS_CLIPCHILDREN = 0x0200_0000`, `WS_EX_DLGMODALFRAME = 0x0000_0001`, `WS_EX_WINDOWEDGE = 0x0000_0100`, `WS_EX_CLIENTEDGE = 0x0000_0200`, `WS_EX_APPWINDOW = 0x0004_0000`.

- [ ] **Step 4: Chạy test, xác nhận đạt**

Run: `cargo test -p offtab-core style::`
Expected: PASS, 6 test.

- [ ] **Step 5: Commit**

```bash
git add crates/offtab-core/src/style.rs crates/offtab-core/src/lib.rs
git commit -m "feat(core): phep tinh style quan ly va khoi phuc"
```

---

### Task 3: `offtab.exe --restore-all` (mốc 0 — nút thoát hiểm)

Làm trước mọi tính năng: từ Task 8 trở đi mỗi lần chạy thử đều có thể để lại cửa sổ Word cụt đầu trên máy làm việc thật.

**Files:**
- Create: `crates/offtab-host/Cargo.toml`, `crates/offtab-host/src/main.rs`, `crates/offtab-host/src/win/mod.rs`, `crates/offtab-host/src/win/window.rs`, `crates/offtab-host/src/win/discover.rs`, `crates/offtab-host/src/restore.rs`
- Modify: `Cargo.toml` (thêm member)

**Interfaces:**
- Consumes: `AppKind` (Task 1), `style::{WindowStyles, default_restored}` (Task 2)
- Produces:
  - `win::window::get_styles(hwnd: HWND) -> WindowStyles`
  - `win::window::set_styles(hwnd: HWND, s: WindowStyles)` — gọi `SetWindowLongPtrW` hai lần rồi `SetWindowPos(.., SWP_NOMOVE|SWP_NOSIZE|SWP_NOZORDER|SWP_FRAMECHANGED)`
  - `win::discover::office_windows() -> Vec<(HWND, AppKind, String)>` — `EnumWindows`, lọc theo class, trả kèm tiêu đề
  - `restore::restore_all() -> usize` — trả số cửa sổ đã sửa

- [ ] **Step 1: Viết test thất bại cho phần thuần tuý**

Phần Win32 không unit-test được; phần quyết định được thì có. Trong `crates/offtab-core/src/style.rs`:

```rust
#[test]
fn needs_restore_detects_a_stripped_window() {
    let normal = typical_word_window();
    let stripped = managed(normal);
    assert!(!needs_restore(normal));
    assert!(needs_restore(stripped));
}
```

- [ ] **Step 2: Chạy test, xác nhận thất bại**

Run: `cargo test -p offtab-core needs_restore`
Expected: FAIL — `needs_restore` chưa tồn tại.

- [ ] **Step 3: Hiện thực `style::needs_restore(s: WindowStyles) -> bool`**

Đúng khi thiếu `WS_CAPTION` **hoặc** thiếu `WS_THICKFRAME`. Dùng để `--restore-all` không đụng vào cửa sổ vốn đã bình thường.

- [ ] **Step 4: Chạy test, xác nhận đạt**

Run: `cargo test -p offtab-core needs_restore`
Expected: PASS.

- [ ] **Step 5: Hiện thực `offtab-host`**

`main.rs`: đặt DPI awareness v2, phân tích tham số dòng lệnh. Chỉ nhận `--restore-all` ở task này; tham số khác thì in hướng dẫn và thoát mã 2.

`restore::restore_all`: với mỗi cửa sổ từ `office_windows()`, nếu `needs_restore` thì `set_styles(hwnd, default_restored(current))`, gọi `ITaskbarList::AddTab`, `ShowWindow(SW_SHOW)`. In từng dòng `đã khôi phục: <tiêu đề>` và tổng số ở cuối.

- [ ] **Step 6: Chạy khi không có Office nào mở**

Run: `cargo run -p offtab-host -- --restore-all`
Expected: thoát mã 0, in `đã khôi phục 0 cửa sổ`.

- [ ] **Step 7: Kiểm tay với một cửa sổ bị làm hỏng có chủ ý**

**Hỏi người dùng trước.** Mở một tài liệu bỏ đi, dùng spike cũ (`D:\Code\offtab-spike`, chế độ `--glue --no-attach --only=SPIKE_`) để bỏ caption, tắt spike bằng cách kill process (giả lập host chết), rồi chạy `--restore-all`.
Expected: cửa sổ Word lấy lại thanh tiêu đề, viền kéo, nút thu nhỏ/phóng to, và mục trên taskbar.

- [ ] **Step 8: Commit**

```bash
git add -A
git commit -m "feat(host): lenh --restore-all, nut thoat hiem truoc moi thu khac"
```

---

### Task 4: Phép tính hình học

**Files:**
- Create: `crates/offtab-core/src/layout.rs`
- Modify: `crates/offtab-core/src/lib.rs`

**Interfaces:**
- Consumes: —
- Produces:
  - `layout::Rect { pub left: i32, pub top: i32, pub right: i32, pub bottom: i32 }` với `width()`, `height()`
  - `layout::STRIP_HEIGHT_DIP: i32 = 34`, `TAB_MIN_W_DIP: i32 = 120`, `TAB_MAX_W_DIP: i32 = 240`, `BUTTON_W_DIP: i32 = 46`
  - `layout::scale(dip: i32, dpi: u32) -> i32`
  - `layout::document_rect(group: Rect, dpi: u32) -> Rect`
  - `layout::tab_width(strip_w: i32, tab_count: usize, dpi: u32) -> i32`
  - `layout::hit_test(strip_w: i32, tab_count: usize, dpi: u32, x: i32, y: i32) -> Hit`
  - `layout::Hit` = `Tab(usize) | TabClose(usize) | NewTab | Minimize | Maximize | CloseGroup | Caption | Nothing`
  - `layout::clamp_to_monitors(group: Rect, monitors: &[Rect]) -> Rect`
  - `layout::nc_hit(frame: Rect, x: i32, y: i32, dpi: u32) -> NcZone`
  - `layout::NcZone` = `Left | Right | Top | Bottom | TopLeft | TopRight | BottomLeft | BottomRight | Caption | Client`, với `RESIZE_EDGE_DIP: i32 = 8`

- [ ] **Step 1: Viết test thất bại**

```rust
#[test]
fn document_rect_sits_under_the_strip() {
    let g = Rect { left: 100, top: 200, right: 1100, bottom: 900 };
    let d = document_rect(g, 96);
    assert_eq!(d, Rect { left: 100, top: 234, right: 1100, bottom: 900 });
}

#[test]
fn document_rect_scales_with_dpi() {
    let g = Rect { left: 0, top: 0, right: 1000, bottom: 1000 };
    assert_eq!(document_rect(g, 192).top, 68); // 34 dip * 2
}

#[test]
fn tabs_shrink_to_fit_but_not_below_minimum() {
    assert_eq!(tab_width(1000, 2, 96), 240);  // thua cho -> rong toi da
    assert_eq!(tab_width(1000, 20, 96), 120); // chat -> dung toi thieu, cho tran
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
    let only = Rect { left: 0, top: 0, right: 1920, bottom: 1080 };
    let orphaned = Rect { left: 2400, top: 100, right: 3400, bottom: 800 };
    let c = clamp_to_monitors(orphaned, &[only]);
    assert!(c.left >= only.left && c.right <= only.right);
    assert_eq!(c.width(), orphaned.width()); // giu nguyen kich thuoc, chi doi vi tri
}

#[test]
fn clamp_leaves_a_visible_group_alone() {
    let m = Rect { left: 0, top: 0, right: 1920, bottom: 1080 };
    let g = Rect { left: 100, top: 100, right: 900, bottom: 700 };
    assert_eq!(clamp_to_monitors(g, &[m]), g);
}

#[test]
fn nc_hit_finds_edges_and_corners() {
    let f = Rect { left: 0, top: 0, right: 1000, bottom: 600 };
    assert_eq!(nc_hit(f, 2, 300, 96), NcZone::Left);
    assert_eq!(nc_hit(f, 998, 300, 96), NcZone::Right);
    assert_eq!(nc_hit(f, 500, 598, 96), NcZone::Bottom);
    assert_eq!(nc_hit(f, 2, 2, 96), NcZone::TopLeft);
    assert_eq!(nc_hit(f, 998, 598, 96), NcZone::BottomRight);
}

#[test]
fn nc_hit_inside_the_strip_is_caption_so_windows_handles_drag_and_snap() {
    let f = Rect { left: 0, top: 0, right: 1000, bottom: 600 };
    assert_eq!(nc_hit(f, 500, 17, 96), NcZone::Caption);
}

#[test]
fn nc_hit_resize_edge_scales_with_dpi() {
    let f = Rect { left: 0, top: 0, right: 1000, bottom: 600 };
    // o 192 dpi mep rong 16px, nen x=12 van la mep
    assert_eq!(nc_hit(f, 12, 300, 192), NcZone::Left);
    assert_eq!(nc_hit(f, 12, 300, 96), NcZone::Caption);
}
```

- [ ] **Step 2: Chạy test, xác nhận thất bại**

Run: `cargo test -p offtab-core layout::`
Expected: FAIL — module chưa tồn tại.

- [ ] **Step 3: Hiện thực `layout.rs`**

`scale` làm tròn xuống: `dip * dpi as i32 / 96`. Thứ tự hit test: ba nút cửa sổ (phải sang trái) → nút `+` → các tab (nút đóng của tab trước thân tab) → còn lại là `Caption`. `clamp_to_monitors` chọn màn hình giao nhiều nhất với `group`; nếu giao bằng 0 thì lấy màn hình đầu danh sách, rồi dịch `group` vào trong mà giữ nguyên kích thước (co lại nếu lớn hơn màn hình).

`nc_hit` xét mép trước (`RESIZE_EDGE_DIP` sau khi `scale`), góc trước cạnh; phần còn lại trong dải thanh tab là `Caption`, dưới dải đó là `Client`. Tách khỏi `hit_test` vì `hit_test` nói "người dùng bấm vào cái gì", còn `nc_hit` nói "Windows nên coi đây là phần nào của khung cửa sổ" — Task 10 chỉ việc ánh xạ `NcZone` sang hằng số `HT*`.

- [ ] **Step 4: Chạy test, xác nhận đạt**

Run: `cargo test -p offtab-core layout::`
Expected: PASS, 11 test.

- [ ] **Step 5: Commit**

```bash
git add crates/offtab-core/src/layout.rs crates/offtab-core/src/lib.rs
git commit -m "feat(core): hinh hoc thanh tab, hit test va clamp theo man hinh"
```

---

### Task 5: Mô hình tab

**Files:**
- Create: `crates/offtab-core/src/model.rs`
- Modify: `crates/offtab-core/src/lib.rs`

**Interfaces:**
- Consumes: `AppKind` (Task 1), `WindowStyles` (Task 2), `Rect` (Task 4)
- Produces:
  - `model::Hwnd = isize` (core không dùng kiểu của crate `windows`)
  - `model::TabState` = `Attached | Detached`
  - `model::Tab { pub hwnd: Hwnd, pub title: String, pub path: Option<String>, pub original: WindowStyles, pub original_rect: Rect, pub state: TabState }`
  - `model::Group { pub app: AppKind, pub tabs: Vec<Tab>, pub active: Option<usize>, pub geometry: Option<Rect>, pub maximized: bool }`
  - `model::Model` với: `new()`, `add(app, Tab)`, `remove(hwnd) -> Option<Tab>`, `activate(hwnd)`, `detach(hwnd) -> bool`, `reattach(hwnd) -> bool`, `group(app) -> Option<&Group>`, `group_mut(app)`, `app_of(hwnd) -> Option<AppKind>`, `tab(hwnd) -> Option<&Tab>`, `attached(app) -> impl Iterator<Item = &Tab>`, `display_titles(app) -> Vec<String>`, `apps() -> Vec<AppKind>`

- [ ] **Step 1: Viết test thất bại**

```rust
#[test]
fn adding_the_first_tab_makes_it_active() { /* add 1 -> active == Some(0) */ }

#[test]
fn removing_the_active_tab_activates_its_right_neighbour() {
    // 3 tab, active = 1, remove tab 1 -> active = 1 (tab cu thu 2 truot sang)
}

#[test]
fn removing_the_last_tab_activates_the_left_neighbour() {
    // 3 tab, active = 2, remove tab 2 -> active = Some(1)
}

#[test]
fn removing_the_only_tab_drops_the_group() {
    // sau khi remove, model.group(AppKind::Word) == None
}

#[test]
fn active_never_points_at_a_detached_tab() {
    // 2 tab, active = 0, detach tab 0 -> active = Some(1), state[0] == Detached
}

#[test]
fn detaching_the_only_attached_tab_leaves_no_active() {
    // 1 tab, detach -> active == None, group van ton tai (de con Nhap lai)
}

#[test]
fn reattach_puts_the_tab_back_and_activates_it() { }

#[test]
fn remove_is_idempotent_for_an_unknown_hwnd() {
    assert!(m.remove(999).is_none());
}

// Review Focus #3
#[test]
fn two_windows_of_one_document_get_numbered_titles() {
    // hai tab cung path "C:\\a\\Bao cao.docx"
    assert_eq!(m.display_titles(AppKind::Word), vec!["Bao cao.docx", "Bao cao.docx:2"]);
}

#[test]
fn two_windows_of_one_document_are_independent() {
    // remove tab dau khong dung toi tab sau; sau do titles == ["Bao cao.docx"]
}

#[test]
fn tabs_without_a_path_are_never_numbered() {
    // hai tai lieu moi chua luu ("Document1", "Document2") giu nguyen ten
}
```

- [ ] **Step 2: Chạy test, xác nhận thất bại**

Run: `cargo test -p offtab-core model::`
Expected: FAIL — module chưa tồn tại.

- [ ] **Step 3: Hiện thực `model.rs`**

Bất biến phải giữ sau **mọi** thao tác: `active` hoặc là `None`, hoặc trỏ tới một tab `Attached`. Viết một hàm riêng `fn fix_active(&mut self, app: AppKind)` gọi ở cuối `remove`, `detach`, `reattach`, và dùng nó ở mọi chỗ thay vì sửa `active` rải rác.

`display_titles` đánh số theo thứ tự xuất hiện, chỉ khi `path` trùng nhau và `Some`.

- [ ] **Step 4: Chạy test, xác nhận đạt**

Run: `cargo test -p offtab-core model::`
Expected: PASS, 11 test.

- [ ] **Step 5: Commit**

```bash
git add crates/offtab-core/src/model.rs crates/offtab-core/src/lib.rs
git commit -m "feat(core): mo hinh tab theo nhom ung dung, tach va nhap lai"
```

---

### Task 6: File trạng thái và khôi phục orphan

**Files:**
- Create: `crates/offtab-core/src/state.rs`
- Modify: `crates/offtab-core/Cargo.toml` (thêm `serde` với feature `derive`, `serde_json`), `crates/offtab-core/src/lib.rs`, `crates/offtab-core/src/style.rs` (derive serde cho `WindowStyles`), `crates/offtab-core/src/layout.rs` (derive serde cho `Rect`)

**Interfaces:**
- Consumes: `AppKind`, `WindowStyles`, `Rect`, `Hwnd`
- Produces:
  - `state::Orphan { pub hwnd: Hwnd, pub original: WindowStyles, pub original_rect: Rect }`
  - `state::GroupGeometry { pub rect: Rect, pub maximized: bool }`
  - `state::PersistedState { pub groups: BTreeMap<AppKind, GroupGeometry>, pub detached_paths: BTreeSet<String>, pub orphans: Vec<Orphan> }` với `Default`
  - `state::load(path: &Path) -> PersistedState` — thiếu file hoặc hỏng đều trả `Default`, không panic
  - `state::save(path: &Path, s: &PersistedState) -> std::io::Result<()>` — ghi qua file tạm rồi `rename`

- [ ] **Step 1: Viết test thất bại**

```rust
#[test]
fn round_trip_preserves_everything() { /* save roi load == ban dau */ }

#[test]
fn missing_file_loads_as_default() {
    assert_eq!(load(Path::new("khong-ton-tai.json")), PersistedState::default());
}

// Review Focus #2
#[test]
fn corrupt_file_loads_as_default_instead_of_panicking() {
    // ghi "{ rac rac" vao file roi load
    assert_eq!(load(&p), PersistedState::default());
}

#[test]
fn orphans_survive_a_round_trip() {
    // mot orphan voi style da bi strip; sau load van doc duoc original de khoi phuc
}

#[test]
fn save_is_atomic_and_leaves_no_temp_file() {
    // sau save, thu muc chi co dung 1 file
}
```

- [ ] **Step 2: Chạy test, xác nhận thất bại**

Run: `cargo test -p offtab-core state::`
Expected: FAIL.

- [ ] **Step 3: Hiện thực `state.rs`**

`BTreeMap`/`BTreeSet` để JSON ổn định giữa các lần ghi, dễ so sánh khi debug. `save` ghi ra `<path>.tmp` rồi `std::fs::rename` — nếu host chết giữa chừng thì file cũ vẫn nguyên.

- [ ] **Step 4: Chạy test, xác nhận đạt**

Run: `cargo test -p offtab-core state::`
Expected: PASS, 5 test.

- [ ] **Step 5: Hiện thực đường dẫn file trong host**

Trong `crates/offtab-host/src/paths.rs`: `state_file() -> PathBuf` = `%LOCALAPPDATA%\OffTab\state.json`, tạo thư mục nếu chưa có.

- [ ] **Step 6: Nối khôi phục orphan vào lúc host khởi động**

Trong `restore.rs`: `restore_orphans(state: &mut PersistedState) -> usize`. Với mỗi orphan, nếu `IsWindow(hwnd)` còn đúng **và** class vẫn là một class Office thì đặt lại style gốc và rect gốc; dù khôi phục được hay không cũng xoá khỏi danh sách. Gọi ngay đầu `main`, trước khi làm gì khác.

- [ ] **Step 7: Chạy test và kiểm tay**

Run: `cargo test` (toàn workspace) — Expected: PASS.
Kiểm tay: tạo tay một `state.json` có một orphan trỏ tới `HWND` không tồn tại, chạy `offtab.exe`, xác nhận không crash và `state.json` còn lại danh sách orphan rỗng.

- [ ] **Step 8: Commit**

```bash
git add -A
git commit -m "feat(core): file trang thai va khoi phuc cua so orphan luc khoi dong"
```

---

### Task 7: Cửa sổ thanh tab và phần vẽ

Chưa đụng tới Office. Kết thúc task này là nhìn thấy thanh tab thật, vẽ từ dữ liệu giả.

**Files:**
- Create: `crates/offtab-host/src/frame.rs`, `crates/offtab-host/src/render.rs`
- Modify: `crates/offtab-host/src/main.rs` (thêm cờ `--demo`), `crates/offtab-host/Cargo.toml`

**Interfaces:**
- Consumes: `model::Model`, `layout::*`
- Produces:
  - `frame::Frame` — một cửa sổ thanh tab của một `AppKind`; `Frame::create(app: AppKind) -> Result<Frame>`, `Frame::hwnd(&self) -> HWND`, `Frame::set_geometry(&self, r: Rect)`, `Frame::redraw(&self)`
  - `frame::FrameMsg` — việc người dùng vừa làm, do `wndproc` dịch từ `layout::Hit`: `SelectTab(usize) | CloseTab(usize) | NewTab | Minimize | ToggleMaximize | CloseGroup`
  - `render::TabStripRenderer::draw(&mut self, titles: &[String], active: Option<usize>, dpi: u32, size: (i32,i32))`

- [ ] **Step 1: Dựng cửa sổ**

Class riêng cho mỗi app (`OffTabFrameWord`, `OffTabFrameExcel`, `OffTabFramePpt`). Style: `WS_POPUP | WS_CLIPCHILDREN` — **không** `WS_CAPTION`, **không** `WS_EX_TOOLWINDOW` (thiết kế §7.2: nó phải có mục trên taskbar). Đặt icon theo app bằng `WM_SETICON`.

- [ ] **Step 2: Vẽ bằng Direct2D**

Theo khuôn mẫu `D:\Code\windock`: một `ID2D1HwndRenderTarget`, DirectWrite cho chữ, vẽ lại trong `WM_PAINT`. Chiều rộng tab lấy từ `layout::tab_width`, vị trí nút lấy từ cùng hằng số mà `layout::hit_test` dùng — **không** tính lại bằng số rời rạc trong `render.rs`, nếu không hai bên sẽ lệch nhau.

- [ ] **Step 3: Nối chuột vào `layout::hit_test`**

`WM_LBUTTONDOWN` / `WM_MBUTTONDOWN` gọi `hit_test` rồi sinh `FrameMsg`. Chuột giữa trên thân tab sinh `CloseTab`.

- [ ] **Step 4: Chạy thử bằng dữ liệu giả**

Run: `cargo run -p offtab-host -- --demo`
Expected: hiện một thanh tab với 3 tab giả ("Bao cao.docx", "Hop dong.docx", "Phu luc.docx"), tab đang chọn khác màu, bấm tab nào thì tab đó sáng lên, in `FrameMsg` ra console. Không có cửa sổ Office nào bị đụng tới.

- [ ] **Step 5: Kiểm DPI**

Chạy `--demo`, kéo cửa sổ sang màn hình khác DPI (hoặc đổi tỉ lệ hiển thị).
Expected: chữ và tab đổi kích thước đúng, không mờ.

- [ ] **Step 6: Commit**

```bash
git add -A
git commit -m "feat(host): cua so thanh tab, ve bang Direct2D, hit test chuot"
```

---

### Task 8: Nhận và nhả một cửa sổ Office

Task đầu tiên chạm vào Office thật. **Bắt buộc có `--sandbox-only` trước khi chạy.**

**Files:**
- Create: `crates/offtab-host/src/adopt.rs`
- Create: `crates/offtab-core/src/filter.rs`
- Modify: `crates/offtab-host/src/main.rs`, `crates/offtab-core/src/lib.rs`

**Interfaces:**
- Consumes: `style::managed`, `model::Tab`, `layout::document_rect`, `state::Orphan`
- Produces:
  - `filter::WindowFacts { pub visible: bool, pub width: i32, pub height: i32, pub title: String, pub owner_is_null: bool, pub low_integrity: bool }`
  - `filter::is_document_window(f: &WindowFacts) -> bool`
  - `win::process::is_low_integrity(hwnd: HWND) -> bool` — `GetWindowThreadProcessId` → `OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION)` → `GetTokenInformation(TokenIntegrityLevel)`, so với `SECURITY_MANDATORY_MEDIUM_RID`. Lỗi thì trả `false`.
  - `adopt::adopt(hwnd, app, group_rect, dpi, state: &mut PersistedState) -> Tab`
  - `adopt::release(tab: &Tab, state: &mut PersistedState)`

- [ ] **Step 1: Viết test thất bại cho bộ lọc (Review Focus #5)**

```rust
fn real_doc() -> WindowFacts {
    WindowFacts { visible: true, width: 1200, height: 800,
                  title: "Bao cao.docx - Word".into(), owner_is_null: true,
                  low_integrity: false }
}

#[test]
fn a_real_document_window_is_accepted() {
    assert!(is_document_window(&real_doc()));
}

#[test]
fn words_hidden_internal_window_is_rejected() {
    let f = WindowFacts { visible: false, ..real_doc() };
    assert!(!is_document_window(&f));
}

#[test]
fn a_zero_sized_window_is_rejected() {
    let f = WindowFacts { width: 0, height: 0, ..real_doc() };
    assert!(!is_document_window(&f));
}

#[test]
fn an_untitled_window_is_rejected() {
    let f = WindowFacts { title: String::new(), ..real_doc() };
    assert!(!is_document_window(&f));
}

#[test]
fn an_owned_window_is_rejected_because_it_is_a_dialog() {
    let f = WindowFacts { owner_is_null: false, ..real_doc() };
    assert!(!is_document_window(&f));
}

#[test]
fn a_protected_view_window_is_rejected() {
    // Protected View chay trong tien trinh sandbox integrity thap. Nhan no vao tab
    // la hong: tien trinh do chet va tai lieu mo lai o tien trinh chinh ngay khi
    // nguoi dung bam "Enable Editing". Dung integrity level, khong doan theo tieu
    // de — tieu de doi theo ngon ngu Office.
    let f = WindowFacts { low_integrity: true, ..real_doc() };
    assert!(!is_document_window(&f));
}
```

- [ ] **Step 2: Chạy test, xác nhận thất bại**

Run: `cargo test -p offtab-core filter::`
Expected: FAIL.

- [ ] **Step 3: Hiện thực `filter.rs` và `adopt.rs`**

`adopt` theo đúng thứ tự này, và **thứ tự là một phần của yêu cầu** (Review Focus #2): đọc style và rect gốc → **ghi `Orphan` vào `state.json` và `save` ngay** → mới `set_styles(managed(...))` → `SetWindowPos` vào `document_rect` → `ITaskbarList::DeleteTab`. Nếu host chết giữa bước 3 và 5 thì lần sau vẫn khôi phục được.

`release` làm ngược lại và xoá `Orphan` tương ứng sau cùng.

- [ ] **Step 4: Chạy test, xác nhận đạt**

Run: `cargo test -p offtab-core filter::`
Expected: PASS, 6 test.

- [ ] **Step 5: Thêm `--sandbox-only`**

Khi bật, host chỉ nhận cửa sổ có đường dẫn nằm dưới `%LOCALAPPDATA%\OffTab\sandbox\`. Mặc định **bật** cho tới hết kế hoạch này. Tạo sẵn thư mục đó cùng hai file `.docx` bỏ đi.

- [ ] **Step 6: Quét những cửa sổ đã mở sẵn lúc host khởi động**

Host hay được bật khi Word **đã** mở sẵn tài liệu, và `WinEventHook` ở Task 11 chỉ bắt được cái mở **sau đó**. Nên ngay sau phần khôi phục orphan, `main` gọi `win::discover::office_windows()`, lọc bằng `is_document_window`, rồi `adopt` từng cửa sổ. Đây là đường duy nhất để có tab trong kế hoạch này; Task 11 chỉ bổ sung cho các cửa sổ mở về sau.

- [ ] **Step 7: Kiểm tay — nhận một cửa sổ Word**

**Hỏi người dùng trước.** Mở một file trong sandbox, chạy `cargo run -p offtab-host -- --sandbox-only`.
Expected: Word mất caption, nằm khít dưới thanh tab, biến khỏi taskbar; thanh tab hiện tên file.

- [ ] **Step 8: Chạy bảng kiểm tay đầy đủ**

Cả 7 mục của bảng kiểm trong Global Constraints. Mục 1–5 là chỗ hướng A đã chết — nếu mục nào trượt thì **dừng lại**, không đi tiếp, vì nghĩa là một ràng buộc cứng đã bị vi phạm ở đâu đó. Ghi kết quả vào `docs/kiem-thu/task-08.md`.

- [ ] **Step 9: Commit**

```bash
git add -A
git commit -m "feat(host): nhan va nha cua so Office, quet san cua so da mo"
```

---

### Task 9: Chuyển tab, đóng tab, tab mới

**Files:**
- Modify: `crates/offtab-host/src/main.rs`, `crates/offtab-host/src/adopt.rs`
- Create: `crates/offtab-host/src/app.rs` (nối `Model` với `Frame`)

**Interfaces:**
- Consumes: `FrameMsg` (Task 7), `Model` (Task 5), `adopt` (Task 8)
- Produces: `app::App` với `App::handle(&mut self, app: AppKind, msg: FrameMsg)`, `App::sync_group(&mut self, app: AppKind)` (đặt lại vị trí cửa sổ đang chọn, ẩn các cửa sổ khác, vẽ lại thanh tab)

- [ ] **Step 1: Hiện thực chuyển tab**

`SelectTab(i)` → `Model::activate` → `sync_group`: `ShowWindow(SW_HIDE)` mọi tab `Attached` khác, `ShowWindow(SW_SHOW)` + `SetWindowPos(document_rect)` + `SetForegroundWindow` cho tab đang chọn. **Không** `SetFocus` xuyên process.

- [ ] **Step 2: Hiện thực đóng tab**

`CloseTab(i)` → `PostMessageW(hwnd, WM_CLOSE, 0, 0)`. Không gỡ tab khỏi mô hình ở đây: Office có thể hỏi "Lưu thay đổi?" và người dùng có thể bấm Cancel. Tab chỉ biến mất khi Task 11 nhận được tin cửa sổ đã bị huỷ.

- [ ] **Step 3: Hiện thực nút `+`**

`NewTab` → `ShellExecuteW` mở một tài liệu trống của app tương ứng (`winword.exe /w`, `excel.exe`, `powerpnt.exe`). Cửa sổ mới sẽ được Task 11 nhặt vào.

- [ ] **Step 4: Kiểm tay**

Mở 3 file sandbox. Chuyển qua lại từng tab; đóng một tab bằng nút `×` và bằng chuột giữa; sửa một tài liệu rồi đóng và bấm Cancel.
Expected: chuyển tab mượt, đúng file; bấm Cancel thì tab **vẫn còn** và tài liệu không mất.

- [ ] **Step 5: Chạy lại bảng kiểm tay**

Ghi vào `docs/kiem-thu/task-09.md`.

- [ ] **Step 6: Commit**

```bash
git add -A
git commit -m "feat(host): chuyen tab, dong tab qua WM_CLOSE, nut tab moi"
```

---

### Task 10: Thanh tab làm thanh tiêu đề thay thế

Khối việc lớn nhất của kế hoạch. Không phụ thuộc Office — kiểm được bằng `--demo`.

**Files:**
- Modify: `crates/offtab-host/src/frame.rs`
- Create: `crates/offtab-host/src/nonclient.rs`

**Interfaces:**
- Consumes: `layout::Hit`, `layout::clamp_to_monitors`
- Produces: `nonclient::hit_test_nc(frame: HWND, pt: POINT, dpi: u32) -> LRESULT` (trả `HTCAPTION`, `HTMINBUTTON`, `HTMAXBUTTON`, `HTCLOSE`, `HTLEFT`/`HTRIGHT`/`HTTOP`/`HTBOTTOM` và bốn góc, `HTCLIENT`)

- [ ] **Step 1: `WM_NCHITTEST`**

`nonclient::hit_test_nc` là một lớp ánh xạ mỏng, **không tự tính toạ độ**: gọi `layout::nc_hit` (Task 4, đã có test) rồi đổi `NcZone` sang `HTLEFT`/`HTRIGHT`/`HTTOP`/`HTBOTTOM`/bốn góc/`HTCAPTION`/`HTCLIENT`; riêng khi `NcZone::Caption` thì hỏi thêm `layout::hit_test` để ba nút cửa sổ trả `HTMINBUTTON`/`HTMAXBUTTON`/`HTCLOSE`, còn thân tab và nút `+` trả `HTCLIENT`.

`HTCAPTION` ở vùng trống là thứ cho Windows tự lo kéo di chuyển, nháy đúp phóng to, Aero Snap, Win+Mũi tên và Snap Layouts — không tự viết lại những thứ đó.

- [ ] **Step 2: Nút cửa sổ**

Xử lý `WM_NCLBUTTONDOWN` cho `HTMINBUTTON`/`HTCLOSE`: thu nhỏ cả nhóm, đóng cả nhóm (gửi `WM_CLOSE` cho từng tab theo thứ tự, dừng nếu còn tab sau khi hết lượt — nghĩa là người dùng đã bấm Cancel).

- [ ] **Step 3: Đồng bộ cửa sổ Office trong cùng lượt message**

`WM_WINDOWPOSCHANGED` của frame → tính `document_rect` → `SetWindowPos` cửa sổ đang chọn **ngay trong lượt đó**, không hoãn, không qua hook. Đây là điều kiện để không giật khi kéo và khi Snap (thiết kế §7.2).

- [ ] **Step 4: Thu nhỏ và khôi phục**

Frame thu nhỏ → `ShowWindow(SW_HIDE)` cửa sổ Office đang chọn. Khôi phục → hiện lại và đặt vị trí lại. Mục taskbar của frame là đường quay lại duy nhất, nên nó phải luôn tồn tại.

- [ ] **Step 5: DPI và đổi màn hình (Review Focus #4)**

`WM_DPICHANGED`: nhận rect đề nghị từ `lParam`, áp dụng, vẽ lại, đồng bộ cửa sổ Office. `WM_DISPLAYCHANGE`: liệt kê màn hình bằng `EnumDisplayMonitors`, chạy `clamp_to_monitors`, dời nhóm nếu cần.

- [ ] **Step 6: Kiểm tay bằng `--demo`**

Kéo di chuyển; kéo từng mép và từng góc; nháy đúp; Win+Mũi tên trái/phải; Win+Up; kéo lên cạnh trên màn hình (Snap Layouts); thu nhỏ rồi bấm mục taskbar để quay lại; Alt+Space; kéo sang màn hình khác DPI.
Expected: cư xử y như một cửa sổ bình thường.

- [ ] **Step 7: Kiểm tay với Word thật, rồi chạy bảng kiểm**

Lặp lại Step 6 khi đang có tài liệu sandbox trong tab: cửa sổ Word phải bám khít, không trễ, không nháy. Ghi `docs/kiem-thu/task-10.md`.

- [ ] **Step 8: Commit**

```bash
git add -A
git commit -m "feat(host): thanh tab lam thanh tieu de thay the, snap va dpi"
```

---

### Task 11: Theo dõi cửa sổ bằng WinEventHook

**Files:**
- Create: `crates/offtab-host/src/watch.rs`
- Modify: `crates/offtab-host/src/app.rs`

**Interfaces:**
- Consumes: `Model`, `filter::is_document_window`, `adopt::adopt`
- Produces: `watch::install(tx: Sender<WatchEvent>) -> WatchHandle`; `watch::WatchEvent` = `Appeared(HWND) | Destroyed(HWND) | Foreground(HWND) | Minimized(HWND) | Restored(HWND) | Moved(HWND)`

- [ ] **Step 1: Đặt hook**

`SetWinEventHook` out-of-context cho `EVENT_OBJECT_SHOW`, `EVENT_OBJECT_DESTROY`, `EVENT_SYSTEM_FOREGROUND`, `EVENT_SYSTEM_MINIMIZESTART`, `EVENT_SYSTEM_MINIMIZEEND`, `EVENT_OBJECT_LOCATIONCHANGE`. Bỏ qua mọi sự kiện có `idObject != OBJID_WINDOW` — Word bắn `LOCATIONCHANGE` theo từng nhịp nháy con trỏ.

- [ ] **Step 2: Cửa sổ mới xuất hiện**

`Appeared` → nếu class là Office, `is_document_window` đúng, và (khi bật `--sandbox-only`) đường dẫn hợp lệ → `adopt` và thêm tab.

- [ ] **Step 3: Cửa sổ biến mất (Review Focus #1)**

`Destroyed` → `Model::remove(hwnd)` và **xoá `Orphan` tương ứng**. Không gọi `set_styles` trên handle đã chết. Nếu nhóm rỗng, huỷ cửa sổ thanh tab của app đó.

- [ ] **Step 4: Ẩn hiện thanh tab theo foreground**

`Foreground(h)` → hiện thanh tab của app sở hữu `h` nếu `h` là một tab đang quản lý **hoặc** là cửa sổ do Office mở mà owner của nó là một tab đang quản lý (hộp thoại — thiết kế §7.2 nói rõ là vẫn tính "của mình"). Ngược lại ẩn mọi thanh tab.

- [ ] **Step 5: Kiểm tay**

Mở file sandbox mới khi host đang chạy (phải tự thành tab). Đóng Word bằng `×` của chính Word. Kill `WINWORD.EXE` bằng Task Manager. Chuyển sang Chrome rồi quay lại. Mở hộp thoại Save As rồi chuyển app.
Expected: tab xuất hiện/biến mất đúng; host không crash khi Word bị kill; thanh tab ẩn khi sang Chrome; thanh tab **không** ẩn khi đang mở hộp thoại của Word.

- [ ] **Step 6: Chạy bảng kiểm, ghi `docs/kiem-thu/task-11.md`, commit**

```bash
git add -A
git commit -m "feat(host): theo doi vong doi cua so bang WinEventHook"
```

---

### Task 12: Tách và nhập lại

**Files:**
- Modify: `crates/offtab-host/src/app.rs`, `crates/offtab-host/src/frame.rs`

**Interfaces:**
- Consumes: `Model::detach`, `Model::reattach`, `adopt::release`, `adopt::adopt`, `PersistedState::detached_paths`
- Produces: `FrameMsg::Detach(usize)`, `FrameMsg::Reattach(usize)` (từ menu chuột phải trên tab)

- [ ] **Step 1: Menu chuột phải**

`WM_RBUTTONUP` trên thân tab → `TrackPopupMenu` với "Tách ra" (tab `Attached`) hoặc "Nhập lại" (tab `Detached`).

- [ ] **Step 2: Tách**

`release` cửa sổ (trả style, rect gốc, `ITaskbarList::AddTab`), `Model::detach`, thêm đường dẫn vào `detached_paths`, lưu state. Tab vẫn hiện ở cuối thanh nhưng mờ.

- [ ] **Step 3: Nhập lại**

`adopt` lại, `Model::reattach`, bỏ khỏi `detached_paths`, lưu state.

- [ ] **Step 4: Nhớ qua các lần mở**

Khi `Appeared` và đường dẫn nằm trong `detached_paths` → thêm tab ở trạng thái `Detached`, **không** đụng vào style cửa sổ.

- [ ] **Step 5: Kiểm tay**

Tách một file ra, xếp cạnh một file còn trong tab, kéo chữ giữa hai cửa sổ; đóng Word rồi mở lại file đã tách (phải tự tách sẵn); nhập lại.
Expected: cửa sổ tách ra có đủ thanh tiêu đề và mục taskbar, kéo đi đâu cũng được.

- [ ] **Step 6: Chạy bảng kiểm, ghi `docs/kiem-thu/task-12.md`, commit**

```bash
git add -A
git commit -m "feat(host): tach cua so ra khoi nhom va nhap lai"
```

---

### Task 13: Excel và PowerPoint

**Files:**
- Modify: `crates/offtab-host/src/app.rs`, `crates/offtab-host/src/frame.rs`

**Interfaces:**
- Consumes: mọi thứ đã có. Không thêm interface mới — nếu task này phải thêm, nghĩa là có chỗ hard-code Word ở task trước, sửa chỗ đó thay vì thêm nhánh.

- [ ] **Step 1: Bỏ mọi chỗ hard-code Word**

Run: `rg -n "OpusApp|Word" crates/offtab-host/src`
Expected: chỉ còn trong `AppKind` và trong phần chọn icon. Mọi chỗ khác phải đi qua `AppKind`.

- [ ] **Step 2: Icon và màu theo app**

Word xanh dương, Excel xanh lá, PowerPoint cam (thiết kế §7.2). Icon lấy từ chính file exe của Office bằng `ExtractIconW`, không nhúng ảnh.

- [ ] **Step 3: PowerPoint trình chiếu**

Khi cửa sổ của PowerPoint chuyển sang toàn màn hình trình chiếu, tạm bỏ quản lý và ẩn thanh tab; trả lại khi thoát trình chiếu (thiết kế §9).

- [ ] **Step 4: Kiểm tay cả ba app cùng lúc**

Mở 2 file Word, 2 file Excel, 1 file PowerPoint trong sandbox.
Expected: ba thanh tab riêng, ba mục taskbar riêng, mỗi thanh có tab đang chọn và hình học riêng; chuyển qua lại giữa ba app không làm rối thanh nào.

- [ ] **Step 5: Chạy bảng kiểm trên cả ba app**

Mục 1–6 của bảng kiểm lặp cho Excel (Ctrl+H, F12, Ctrl+P, Insert > Table) và PowerPoint. Ghi `docs/kiem-thu/task-13.md`.

- [ ] **Step 6: Build cả hai bitness**

Run: `cargo build --release --target x86_64-pc-windows-msvc` và `cargo build --release --target i686-pc-windows-msvc`
Expected: cả hai xanh.

- [ ] **Step 7: Commit**

```bash
git add -A
git commit -m "feat(host): ho tro Excel va PowerPoint, moi app mot thanh tab"
```

---

## Xong kế hoạch này là có gì

`offtab.exe` chạy tay, tự dò cửa sổ, tab đầy đủ cho cả ba app, tách/nhập được, nhớ hình học, và có `--restore-all`. Chưa tự bật theo Office và chưa có trình cài — đó là kế hoạch 2 và 3.

Trước khi viết kế hoạch 2, tắt `--sandbox-only` mặc định và dùng thật vài ngày. Thiết kế §12 đặt mốc này làm chỗ quyết định: nếu phần dán khó chịu khi dùng thật thì biết ngay, trước khi bỏ công vào COM.
