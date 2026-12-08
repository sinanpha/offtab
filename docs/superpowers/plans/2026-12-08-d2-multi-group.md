# D2 — Nhiều nhóm tab mỗi ứng dụng — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Mỗi ứng dụng Office có thể có nhiều cửa sổ nhóm tab như Chrome. Tách tab ra thì nó thành một nhóm mới có dải tab riêng. Kéo tab qua lại giữa các nhóm được.

**Architecture:**
- `Model` (core) đổi khoá nhóm từ `AppKind` sang `GroupId`, có danh sách nhóm dùng gần nhất (MRU) cho mỗi app.
- `App` (host) giữ `Frame` theo `GroupId`. Mọi thứ đang theo app (taskbar owner, guard minimize, zfix, reveal) chuyển sang theo nhóm.
- Bỏ hẳn trạng thái `Detached`. "Tách" = chuyển tab sang nhóm mới, cửa sổ Office vẫn được quản lý (không release).

**Tech Stack:** Rust, crate `windows` 0.62, Direct2D strip có sẵn. Test bằng `cargo test --workspace`.

**Spec:** `docs/superpowers/plans/2026-12-08-chrome-like-tabs.md` mục D2, cùng hai quyết định của anh/chị (8/12):
1. Đóng Office rồi mở lại thì mọi tài liệu về chung một nhóm. Bỏ cơ chế nhớ "tab đã tách" (`detached_paths`).
2. Tài liệu mới (mở file, nút +) vào **nhóm dùng gần nhất** của app đó.

## Global Constraints

- Không `SetParent`, không đổi owner, không `AttachThreadInput` trên cửa sổ Office.
- `--restore-all` và lưới an toàn của add-in vẫn phải khôi phục **mọi** tài liệu, dù nằm ở nhóm nào (orphans và mark theo hwnd).
- Chỉ thử trên tài liệu sandbox `%LOCALAPPDATA%\OffTab\sandbox\OFFTAB_SANDBOX_*`.
- Trước khi giả lập chuột/phím: máy rảnh > 60 s, đúng cửa sổ đích. Dừng nếu người dùng đang thao tác.
- Mỗi task là một commit, kết thúc bằng `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`.
- Nhóm chỉ có 1 tab vẫn hiện dải tab.
- Chỉ nhóm cũ nhất của mỗi app ghi vị trí vào `state.json` (`persisted.groups[app]`). Nhóm mở lần đầu vẫn phóng to như hiện nay. Nhóm sinh ra do tách tab thì nổi (không phóng to), đặt tại chỗ thả.

## Review Focus

1. **Đóng tab cuối của một nhóm phụ.** Khung và nút taskbar của nhóm đó biến mất, không để lại dải tab trống; tiêu điểm sang tài liệu khác của app.
2. **Nút thu nhỏ / phóng to / đóng của nhóm A** không đụng tới nhóm B cùng app (`last_minimized`, `taskbar_owner` theo nhóm).
3. **Mở file khi đang có 2 nhóm.** File vào nhóm có tài liệu vừa được đưa lên trước (MRU cập nhật trong `on_foreground`), không phải nhóm đầu.
4. **PowerPoint trình chiếu** ẩn và hiện lại **mọi** nhóm PowerPoint, không chỉ một.
5. **Tài liệu bị đóng (Office tự đóng) giữa lúc đang kéo nhóm của nó.** Kéo kết thúc sạch, không panic, không còn khung mồ côi.

Test cho từng dòng được ghi trong task sở hữu đoạn code tương ứng.

---

### Task 1: Model nhiều nhóm (`GroupId`, MRU, chuyển tab giữa các nhóm)

**Files:**
- Modify: `crates/offtab-core/src/model.rs`
- Test: các test trong `model.rs`

**Interfaces:**
- Produces:
  - `#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Debug)] pub struct GroupId(pub u32);`
  - `Group { pub id: GroupId, pub app, pub tabs, pub active, pub geometry, pub maximized }`
  - `Model::add(&mut self, app, tab) -> Option<GroupId>`: vào `recent_group(app)`, tạo nhóm nếu app chưa có; `None` nếu hwnd đã có.
  - `Model::split_off(&mut self, hwnd) -> Option<GroupId>`: chuyển tab sang nhóm mới cùng app. `None` nếu nhóm nguồn chỉ có 1 tab.
  - `Model::move_tab(&mut self, hwnd, to: GroupId, index: usize) -> bool`: chuyển sang nhóm khác cùng app, hoặc đổi chỗ trong cùng nhóm (index bị chặn trong khoảng hợp lệ). Tab thành active ở nhóm đích. Nhóm nguồn rỗng thì bị xoá.
  - `Model::merge_group(&mut self, from, into) -> bool`: nối toàn bộ tab của `from` vào cuối `into`, giữ active của `into`, xoá `from`. Hai nhóm phải cùng app.
  - `Model::group(gid)`, `group_mut(gid)`, `group_of(hwnd) -> Option<GroupId>`, `app_of(hwnd)` (giữ nguyên).
  - `Model::groups_of(app) -> Vec<GroupId>` (thứ tự tạo), `group_ids() -> Vec<GroupId>`.
  - `Model::touch(gid)` (đưa lên đầu MRU), `recent_group(app) -> Option<GroupId>`.
  - `Model::reorder(gid, from, to) -> bool` (thay `reorder_attached`), `display_titles(gid) -> Vec<String>`.
  - `activate`, `remove`, `tab` giữ chữ ký theo hwnd.
- Bỏ: `TabState` (và trường `Tab::state`), `detach`, `reattach`, `attached(app)`, `reorder_attached`, `group(app)`, `apps()`.

- [ ] **Step 1: Viết test mới**

```rust
#[test] fn add_goes_to_the_most_recently_used_group_of_the_app()
// add A,B (Word) -> g1; split_off(B) -> g2; touch(g1); add C -> group_of(C)==g1;
// touch(g2); add D -> group_of(D)==g2; add an Excel tab -> its own group, Word groups untouched.
#[test] fn split_off_creates_a_group_and_refuses_a_lone_tab()
// [A,B,C] active B: split_off(B) -> new gid, g1 tabs [A,C] active Some(1) (C), new group [B] active Some(0);
// split_off(B) again -> None.
#[test] fn move_tab_between_groups_drops_the_emptied_group()
// g1 [A,B], g2 [C]: move_tab(C, g1, 1) -> g1 [A,C,B] active C; group(g2)==None; groups_of(Word)==[g1].
#[test] fn move_tab_clamps_the_index_and_reorders_within_a_group()
// move_tab(A, g1, 99) -> A last.
#[test] fn merge_group_appends_and_keeps_the_target_active()
#[test] fn removing_the_last_tab_drops_the_group_and_its_mru_entry()
// recent_group(Word) then names the remaining group.
#[test] fn cross_app_moves_are_refused()  // move_tab(Excel tab, word gid, 0) == false
```

Các test cũ về `detach/reattach/reorder_attached/visual_order` chuyển sang API mới hoặc xoá khi chúng chỉ kiểm tra trạng thái Detached.

- [ ] **Step 2:** `cargo test -p offtab-core model`. Kỳ vọng: lỗi biên dịch (chưa có API mới).
- [ ] **Step 3:** Viết lại `Model`: `groups: Vec<Group>`, `next_id: u32`, `mru: Vec<GroupId>` (đầu = mới nhất). `fix_active(gid)` chỉ cần giữ `active` trong `0..len`. `move_tab` trong cùng nhóm thì giữ nguyên tab active cũ, khác nhóm thì tab được chuyển thành active.
- [ ] **Step 4:** `cargo test -p offtab-core`. Kỳ vọng: PASS (host chưa biên dịch được, phần đó để Task 2).
- [ ] **Step 5:** Chưa commit riêng. Model và host phải xanh cùng nhau nên commit chung với Task 2.

### Task 2: Host theo nhóm (hành vi giữ nguyên: vẫn mỗi app một nhóm)

**Files:**
- Modify:
  - `crates/offtab-host/src/app.rs`: struct `App`, tất cả hàm nhận `app: AppKind` để chỉ nhóm.
  - `crates/offtab-host/src/main.rs`: chế độ demo dùng `FrameMsg` như cũ.
  - `crates/offtab-host/src/frame.rs`: bỏ `detached`, `detached_count`, `set_tabs_with_states` → `set_tabs(titles, active)`.
  - `crates/offtab-host/src/render.rs`: bỏ tham số `detached`.
- Test: các test trong `app.rs`.

**Interfaces:**
- Consumes: Task 1.
- Produces:
  - `App.frames: BTreeMap<GroupId, Frame>`
  - `taskbar_owner: BTreeMap<GroupId, isize>`
  - `last_minimized: BTreeMap<GroupId, MinimizeGuard>`
  - `zfix: Vec<(GroupId, isize, Instant)>`
  - `PendingReveal.group: GroupId`
  - `pub fn handle(&mut self, gid: GroupId, msg: FrameMsg)`
  - `fn sync_group(gid)`, `refresh_strip(gid)`, `release_group(gid)`
  - `fn ensure_frame(gid, seed: HWND, monitors, placement: FramePlacement)` với `enum FramePlacement { Remembered, Floating(Rect) }`. `Remembered` là hành vi hiện tại: rect đã lưu hoặc rect của seed, phóng to. `Floating` đặt khung đúng rect, không phóng to.
  - `fn primary_group(app) -> Option<GroupId>` = `groups_of(app).first()`, dùng cho `persist_group_geometry`.
  - `visual_order(group)` bị xoá: thứ tự trên dải = `group.tabs`.

- [ ] **Step 1:** Cập nhật test có sẵn của `app.rs` sang API mới. Thêm:

```rust
#[test] fn ppt_slideshow_suspends_every_powerpoint_group()      // Review Focus 4
#[test] fn closing_last_tab_of_a_group_drops_its_frame_entry_and_taskbar_owner()  // Review Focus 1, dùng handle giả không hợp lệ
#[test] fn foreground_marks_its_group_most_recent()            // Review Focus 3: on_foreground(doc của g2) -> recent_group(Word)==g2
```

Hai nhóm trong test được tạo bằng `model.split_off`.

- [ ] **Step 2:** `cargo test --workspace`. Kỳ vọng: lỗi biên dịch ở host.
- [ ] **Step 3:** Đổi khoá theo nhóm:
  - Sự kiện theo hwnd: tìm nhóm bằng `model.group_of(hwnd)`.
  - `on_window_appeared`: tài liệu mới vào nhóm `model.add`; nếu nhóm đó chưa có khung thì `ensure_frame(gid, …, Remembered)`.
  - `on_foreground`: gọi `model.touch(gid)`.
  - Trình chiếu PowerPoint: lặp qua `groups_of(PowerPoint)`.
  - `check_strip_zorder` và `poll_frames`: lặp theo `GroupId`.
- [ ] **Step 4:** `cargo test --workspace` PASS. `cargo clippy --workspace` không thêm cảnh báo (hiện 17).
- [ ] **Step 5:** Build release, cài, thử nhanh trên Word sandbox: 3 tab, chuyển tab, Ctrl+Tab, thu nhỏ / phóng to vẫn như cũ. Commit `refactor: key tab groups by GroupId`.

### Task 3: Tách tab thành nhóm mới, kéo tab giữa các nhóm

**Files:**
- Modify:
  - `crates/offtab-host/src/app.rs`: `begin_tear_off`, `finalize_detach` → `end_group_drag`, `detach_tab*`, `merge_all`. Xoá `reattach_tab*`, nhánh Detached trong `on_moved` / `on_move_size_end`, `add_detached_window`, các hàm `*_detached_path`, `detached_count`.
  - `crates/offtab-host/src/frame.rs`: kéo tab khi nhóm chỉ có 1 tab, `FrameMsg`.
  - `crates/offtab-core/src/state.rs`: bỏ `detached_paths`. Tệp cũ vẫn đọc được vì serde bỏ qua trường lạ.
  - `crates/offtab-core/src/layout.rs`: hàm tìm dải tab đích.
- Test: `app.rs`, `layout.rs`, `state.rs`.

**Interfaces:**
- Consumes: Task 2 (`ensure_frame(..., FramePlacement::Floating(rect))`, `model.split_off`, `move_tab`, `merge_group`).
- Produces:
  - `FrameMsg::BeginTearOff { index, screen_x, screen_y }` (giữ nguyên).
  - `FrameMsg::TearOffMoved { screen_x, screen_y }` (mới, gửi mỗi lần chuột di chuyển trong lúc kéo nhóm).
  - `FrameMsg::EndTearOff { screen_x, screen_y }` (thay `{hwnd, reattach_at}`).
  - `Frame::attach_tear_off_drag(frame_to_move: HWND, grab_x, grab_y) -> bool`: giờ truyền **hwnd khung của nhóm được kéo**, không phải hwnd tài liệu.
  - `pub fn drop_target(strips: &[(GroupId, Rect, usize, i32)], exclude: GroupId, x, y, dpi) -> Option<(GroupId, usize)>` trong `layout.rs`. Mỗi phần tử gồm: id, rect client của khung trên màn hình, số tab, scroll_x. Tìm dải tab đầu tiên (thứ tự z, gần nhất trước) chứa điểm trong hành lang `[top - 16 DIP, top + STRIP_HEIGHT_DIP + 20 DIP]`, trả về ô chèn theo `drop_insert_slot`.

**Hành vi:**
- **Kéo tab ra khỏi dải** (nhóm ≥ 2 tab):
  - Gọi `split_off`.
  - Tạo khung nổi mới bằng `ensure_frame(new, doc, Floating(rect))`, với `rect = group_rect_around_document(detached_window_rect(...))`.
  - Tài liệu đi theo khung mới (khung tự đồng bộ tài liệu khi di chuyển).
  - Khung nguồn giữ capture và gọi `attach_tear_off_drag(new_frame_hwnd, …)`.
- **Kéo tab của nhóm chỉ có 1 tab:** vượt ngưỡng tách thì kéo luôn khung của chính nhóm đó (không tạo nhóm mới). Cho phép `can_drag` khi nhóm có ≥ 1 tab.
- **`TearOffMoved`:**
  - Tìm đích bằng `drop_target`, loại trừ nhóm đang kéo, chỉ xét nhóm cùng app.
  - Có đích thì `set_drop_indicator` trên khung đích và `place_above(khung đích, tài liệu đang kéo)`; không thì xoá vạch ở mọi khung.
- **`EndTearOff`:**
  - Có đích: `move_tab(hwnd, đích, slot)`, xoá khung nhóm đã kéo, `sync_group(đích)`, đưa tài liệu lên trước.
  - Không có đích: nhóm mới ở yên chỗ thả, kéo về trong màn hình (`clamp_to_monitors`), đưa lên trước.
- **Menu "Tách ra":** `split_off` rồi đặt khung mới lệch 32 DIP xuống và sang phải so với nhóm nguồn, không phóng to.
- **"Gộp tất cả cửa sổ vào đây":** `merge_group` mọi nhóm khác cùng app vào nhóm này, xoá khung của chúng. Mục menu chỉ bật khi `groups_of(app).len() > 1`.
- Không còn `adopt::release_at` khi tách: cửa sổ vẫn có mark, orphan record giữ nguyên.

- [ ] **Step 1: Test**

```rust
// layout.rs
#[test] fn drop_target_picks_the_strip_under_the_cursor_and_skips_the_dragged_group()
#[test] fn drop_target_ignores_points_below_the_strip_corridor()
// app.rs (handle giả, không gọi Win32 tạo cửa sổ: test qua model + các hàm thuần)
#[test] fn tear_off_end_on_another_strip_moves_the_tab_and_drops_the_empty_group()
#[test] fn merge_all_folds_every_other_group_of_the_app_into_this_one()
#[test] fn closing_a_document_mid_drag_ends_the_drag_cleanly()   // Review Focus 5
// state.rs
#[test] fn old_state_with_detached_paths_still_loads()
```

- [ ] **Step 2:** `cargo test --workspace`. Kỳ vọng: FAIL.
- [ ] **Step 3:** Cài đặt theo phần "Hành vi" ở trên, rồi xoá code Detached.
- [ ] **Step 4:** `cargo test --workspace` PASS, clippy không thêm cảnh báo.
- [ ] **Step 5:** Build, cài, thử trên Word sandbox (xem Task 5), commit `feat: Chrome-style multiple tab groups per app`.

### Task 4: Ctrl+Tab nhường cho Office khi nhóm chỉ có 1 tab

**Files:**
- Modify:
  - `crates/offtab-host/src/win/window.rs`: `set_managed_mark(hwnd, on)` → `set_managed_mark(hwnd, group_size: usize)`, 0 = gỡ mark.
  - `crates/offtab-host/src/app.rs`: cập nhật mark trong `sync_group` cho mọi tab của nhóm.
  - `crates/offtab-addin/src/keys.rs`: thay `tabbed_window_count` bằng đọc giá trị mark của cửa sổ gốc, nuốt phím khi ≥ 2.
- Test: `crates/offtab-core/src/style.rs` hoặc `keys.rs`. Hàm thuần `fn mark_value(group_size: usize) -> usize` (giá trị ≥ 1 khi có mark) và `fn group_size_from_mark(value: usize) -> usize`.

**Interfaces:**
- Produces: giá trị prop `OffTab.Managed` = số tab của nhóm (tối thiểu 1). Add-in cũ chỉ cần prop khác null nên vẫn chạy.

- [ ] **Step 1:** Test `mark_round_trips_group_size` (1 → 1, 5 → 5, 0 → gỡ mark).
- [ ] **Step 2:** Chạy, FAIL.
- [ ] **Step 3:** Cài đặt.
- [ ] **Step 4:** `cargo test --workspace` PASS.
- [ ] **Step 5:** Commit `feat(addin): leave Ctrl+Tab to Office in a single-tab group`.

### Task 5: Kiểm tra thật trên Word

- [ ] Mở 3 tài liệu sandbox.
- [ ] Kéo SANDBOX_3 ra: thấy nhóm mới có dải tab riêng, nổi.
- [ ] Mở file mới khi nhóm mới đang trước: file vào nhóm mới.
- [ ] Kéo tab của nhóm 1 tab sang dải nhóm kia: hiện vạch xanh, thả vào đúng chỗ, nhóm rỗng biến mất.
- [ ] Thu nhỏ / phóng to / đóng nhóm A không ảnh hưởng nhóm B.
- [ ] Ctrl+Tab trong nhóm 1 tab để Word xử lý.
- [ ] Đóng tab cuối của nhóm phụ: khung biến mất.
- [ ] Đóng Word khi có 2 nhóm, mở lại: mọi tài liệu về chung một nhóm.
- [ ] (Chỉ khi anh/chị đồng ý dừng host) `offtab.exe --restore-all`: mọi tài liệu ở mọi nhóm về bình thường.
