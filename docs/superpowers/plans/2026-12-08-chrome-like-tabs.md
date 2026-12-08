# Plan: tab kiểu Chrome — xem trước, chuyển tab, gộp cửa sổ, mép đủ rộng

Ngày: 2026-12-08 · Trạng thái: chờ duyệt

Bốn việc, làm theo thứ tự: A là lỗi (nhỏ, làm trước), B–D là tính năng.

---

## A. Mép trái/phải/dưới bị co (ảnh 3) — LỖI

**Nguyên nhân (đã đo):** từ bước 2, cửa sổ Office giữ `WS_THICKFRAME`. Windows 11 vẽ
viền kéo-giãn *vô hình* quanh cửa sổ đó, nên cái người dùng nhìn thấy (DWM visible bounds)
nhỏ hơn window rect: ở 200% DPI, Book1 có window rect `(0,124,2880,1704)` nhưng visible
bounds là `(11,124,2869,1693)`, tức hụt 11 px ở trái, phải và dưới (trên = 0). OffTab đang
đặt *window rect* = vùng tài liệu, nên phần nhìn thấy bị lõm vào 11 px mỗi bên.

**Sửa:** đặt window rect = vùng tài liệu **nới ra** đúng bằng phần viền vô hình.

1. `offtab-core/src/layout.rs`:
   - `struct Insets { left, top, right, bottom }`
   - `fn insets_between(window: Rect, visible: Rect) -> Insets`, kẹp mỗi cạnh vào khoảng 0..=32
   - `fn expand(rect, Insets) -> Rect` và `fn shrink(rect, Insets) -> Rect`
   - test đơn vị cho cả ba hàm.
2. `offtab-host/src/win/window.rs`: `invisible_insets(hwnd) -> Insets`, lấy
   `GetWindowRect` trừ `DWMWA_EXTENDED_FRAME_BOUNDS`. Nếu cửa sổ đang minimized hoặc DWM lỗi
   thì dùng giá trị dự phòng
   `GetSystemMetricsForDpi(SM_CXSIZEFRAME) + SM_CXPADDEDBORDER` cho trái/phải/dưới, và 0 cho
   cạnh trên.
3. Mọi chỗ *đặt* cửa sổ tài liệu đều dùng `expand(document_rect, insets(doc))`:
   - `adopt::adopt`
   - `sync_active_doc_for`
   - phần đổi kích thước các tab đang cloak
   - `on_moved` (so `rects_close` với rect đã nới)
   - nhánh snap-back.
4. Mọi chỗ *đọc* vị trí tài liệu để dời nhóm (`group_rect_around_document` trong
   `follow_user_moved_doc` / `on_move_size_end`) đều dùng visible bounds, tức
   `shrink(actual, insets)`, để nhóm không lớn dần thêm 11 px sau mỗi lần kéo.
5. Xem lại `FRAME_BORDER_DIP` (5 DIP): khi nhóm maximized, viền khung OffTab có thể bằng 0
   để tài liệu sát mép màn hình như Chrome.

**Kiểm tra:**
- Maximize nhóm Excel/Word, đo visible bounds của tài liệu active: phải bằng đúng work area
  (trừ dải tab).
- Kéo/snap/unsnap 5 lần liên tiếp: kích thước nhóm không trôi.
- `--restore-all` vẫn đúng.

**Có thể sửa luôn** lỗi Win+→ / Win+↑ sau khi đã snap: Windows so rect snap với visible
bounds, và hai giá trị này giờ sẽ khớp. Chưa chắc chắn, sẽ kiểm lại sau khi sửa.

---

## B. Xem trước tab khi rê chuột (ảnh 1)

Hiện tại hover tab chỉ hiện tooltip chữ (`tooltip.rs`). Thay bằng **thẻ xem trước** kiểu
Chrome:

```
┌──────────────────────────────┐
│ Báo cáo Q4.xlsx              │  ← tên (đậm, 1 dòng, cắt …)
│ D:\Work\Reports              │  ← thư mục / host (SharePoint, OneDrive: chỉ host)
│ ┌──────────────────────────┐ │
│ │   ảnh thu nhỏ trực tiếp  │ │  ← DwmRegisterThumbnail của cửa sổ tài liệu
│ └──────────────────────────┘ │
└──────────────────────────────┘
```

1. `offtab-host/src/preview.rs` (mới, thay `tooltip.rs`):
   - popup `WS_POPUP`, `WS_EX_NOACTIVATE | TOOLWINDOW | TOPMOST | TRANSPARENT`
   - góc bo bằng `DWMWA_WINDOW_CORNER_PREFERENCE`, màu theo theme Dark/Light hiện có
   - rộng 260 DIP; phần ảnh tỉ lệ theo cửa sổ tài liệu, cao tối đa 150 DIP.
2. Ảnh: `DwmRegisterThumbnail(card, doc_hwnd)` +
   `DwmUpdateThumbnailProperties(rcDestination, fSourceClientAreaOnly = TRUE, opacity 255)`.
   Hủy bằng `DwmUnregisterThumbnail` khi ẩn thẻ.
3. **Spike trước khi làm** (rủi ro chính): tab không active đang bị DWM cloak. Cần kiểm
   thumbnail của cửa sổ cloak có hình mới không (Task View vẫn hiện được cửa sổ ở desktop
   khác, nên nhiều khả năng là có), có bị đen/cũ không, và tab minimized thì sao.
   - Nếu không có hình: dùng ảnh chụp lần cuối tab còn active (`PrintWindow` lúc chuyển tab,
     lưu bitmap theo HWND).
   - Nếu không có cả cái đó: chỉ hiện tên + đường dẫn + icon app.
4. Hành vi giống Chrome:
   - hiện sau 450 ms (timer có sẵn)
   - khi thẻ đang hiện mà rê sang tab khác thì đổi ngay, không chờ lại
   - ẩn khi bấm, khi bắt đầu kéo, khi chuột rời dải tab, khi đổi tab
   - không hiện cho tab đang active (Chrome có hiện, nhưng ảnh trùng màn hình nên bỏ phần
     ảnh, chỉ để chữ).
5. Dữ liệu: `tab.path` (đã có từ `path_resolver`) tách thành tên tệp + thư mục; URL
   `https://…` chỉ hiện host. Tài liệu chưa lưu thì dòng 2 là "Chưa lưu".

**Kiểm tra:** rê qua 3 tab Excel sandbox, thẻ đổi ngay và có ảnh đúng tài liệu. Rê ra ngoài
thì thẻ tắt. Không cướp focus: gõ trong ô Excel không bị ngắt.

---

## C. Di chuyển giữa các tab như Chrome

Đã có sẵn:
- bấm chọn tab, kéo ngang để sắp xếp, kéo dọc để tách (tear-off)
- bấm giữa để đóng, nút +
- cuộn chuột trên dải tab.

Còn thiếu:

1. **Phím tắt.** Phím đang nằm trong Office nên phải bắt trong add-in
   (`WH_KEYBOARD` thread hook trong tiến trình Office, chỉ trên cửa sổ đã đánh dấu
   `OffTab.Managed`), rồi gửi qua pipe sẵn có tới host thành `SelectTab`.
   - `Ctrl+Tab` / `Ctrl+Shift+Tab`: tab sau / tab trước, vòng tròn. Excel vốn dùng tổ hợp
     này để đổi cửa sổ workbook nên ý nghĩa giống, chỉ đổi thứ tự cho theo dải tab. Word:
     khi con trỏ trong ô bảng, `Ctrl+Tab` chèn ký tự tab, nên trong bảng thì nhường cho Word.
   - Chọn tab theo số (Chrome dùng `Ctrl+1..9`): **không dùng được**, vì Office đã chiếm
     (Excel Ctrl+1 = Format Cells, Ctrl+2 = Bold…; Word Ctrl+1/2/5 = giãn dòng). Đề xuất
     `Ctrl+Alt+1..9` (9 = tab cuối). Cần anh/chị chọn.
2. **Hoạt ảnh khi kéo sắp xếp:** các tab khác trượt mượt sang chỗ trống (~120 ms,
   timer 16 ms trong frame) thay vì nhảy; tab đang kéo đi theo chuột.
3. **Bấm giữ rồi kéo tab ra ngoài:** cửa sổ tài liệu bám theo chuột ngay (đã có
   `attach_tear_off_drag`). Chỉ cần kiểm lại trong shell mode.

---

## D. Book2 "không có chế độ tab" — gộp/tách cửa sổ như Chrome (ảnh 2)

**Hiện trạng đo được:** Book2 (`0x451112`) hiện, không cloak, không có dấu
`OffTab.Managed`. Nhóm Excel lúc đó đang minimized (khung ẩn). Book2 gần như chắc chắn là
**tab đã bị kéo tách ra** (`TabState::Detached`): thiết kế hiện tại để cửa sổ tách ra đứng
một mình, không có dải tab. Kéo nó về chỉ ăn khi thả đúng lên dải tab đang hiện. Khi nhóm
minimized thì không có chỗ thả, nên trông như "không có chế độ tab".

**D0 — xác nhận** (bật `trace.on`, tách một tab sandbox, minimize nhóm). Nếu Book2 không
phải Detached mà là cửa sổ mới bị bỏ sót (lọc sai, hoặc mở khi nhóm minimized) thì sửa lọc
trong `on_window_appeared`.

Hai mức làm, **cần anh/chị chọn**:

**D1 — Gọn (khuyến nghị làm trước, ~1–2 ngày):** vẫn một nhóm mỗi app.
- Kéo bất kỳ cửa sổ Excel/Word nào (Detached *hoặc* chưa nhận) bằng thanh tiêu đề của
  Office lên dải tab thì hiện vạch xanh chỗ chèn; thả ra là gộp vào đúng vị trí. Mở rộng
  nhánh Detached trong `on_moved` / `on_move_size_end` cho cả cửa sổ chưa quản lý.
- Nhóm đang minimized mà kéo cửa sổ khác của cùng app tới gần taskbar/khung thì không có
  chỗ thả. Thay vào đó thêm "Gộp vào nhóm" trên menu chuột phải dải tab và một nút gộp nhỏ.
- Menu chuột phải dải tab: "Gộp tất cả cửa sổ Excel vào đây".

**D2 — Đầy đủ như Chrome (lớn, ~1 tuần):** **nhiều nhóm mỗi app**. Tách tab ra thì nó
thành *một cửa sổ có dải tab riêng*; kéo tab qua lại giữa các nhóm; nhóm còn 1 tab vẫn có
dải tab.
- Model đổi khóa từ `AppKind` sang `GroupId`.
- `frames: HashMap<GroupId, Frame>`.
- Taskbar owner và `state.json` lưu theo nhóm.
- Add-in sink cloak theo nhóm.
- Tear-off tạo `Frame` mới thay vì trả cửa sổ về dạng tự do.

Nên làm D1 trước, D2 sau nếu vẫn muốn.

---

## Thứ tự & cách làm

| # | Việc | Ước lượng | Phụ thuộc |
|---|------|-----------|-----------|
| 1 | A. Mép co (insets) + test | nhỏ | — |
| 2 | B. Spike thumbnail cửa sổ cloak | nhỏ | — |
| 3 | B. Thẻ xem trước | vừa | 2 |
| 4 | D0 + D1 gộp cửa sổ | vừa | — |
| 5 | C. Phím tắt + hoạt ảnh kéo | vừa | — |
| 6 | D2 nhiều nhóm (tùy chọn) | lớn | 4 |

- Mỗi mục là một commit riêng.
- Thử trên tài liệu sandbox. Trước khi giả lập chuột/phím: kiểm tra máy rảnh > 60 s và đúng
  cửa sổ đích.
- Giữ nguyên ràng buộc: không SetParent / đổi owner / AttachThreadInput; `--restore-all`
  phải chạy đúng.
