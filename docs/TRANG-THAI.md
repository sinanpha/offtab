# OffTab — trạng thái

Cập nhật 2026-12-09. Nhánh chính `main`.

Thiết kế: [`docs/design/2026-12-06-offtab-design.md`](design/2026-12-06-offtab-design.md)

Kế hoạch đã chạy xong:

| Kế hoạch | Nội dung |
|---|---|
| [`2026-12-06-offtab-host.md`](superpowers/plans/2026-12-06-offtab-host.md) | Mốc 0–3: host, dải tab, chuyển/đóng tab, theo dõi cửa sổ, Excel & PowerPoint |
| [`2026-12-06-offtab-addin.md`](superpowers/plans/2026-12-06-offtab-addin.md) | Mốc 4–6: IPC Named Pipe, COM add-in x64/x86, trình cài `offtab-setup.exe` |
| [`2026-12-08-chrome-like-tabs.md`](superpowers/plans/2026-12-08-chrome-like-tabs.md) | Tab kiểu Chrome: Ctrl+Tab, kéo trượt sắp xếp, tách/gắn lại, thẻ xem trước |
| [`2026-12-08-d2-multi-group.md`](superpowers/plans/2026-12-08-d2-multi-group.md) | Nhiều nhóm tab mỗi ứng dụng (`GroupId`), kéo tab giữa các nhóm |
| [`2026-12-09-offtab-setup-gui.md`](superpowers/plans/2026-12-09-offtab-setup-gui.md) | `OffTab-Setup.exe` một file, giao diện Windows 11: cài/cập nhật, bật/tắt, gỡ |

## Đã có

- **Dải tab kiểu Chrome** dán trên cửa sổ Office (Word, Excel, PowerPoint), theo theme
  Office (sáng/tối), nhiều màn hình và DPI khác nhau; cuộn khi nhiều tab.
- **Shell mode**: không đổi style cửa sổ Office; host chỉ đánh dấu cửa sổ được quản lý
  (`OffTab.Managed`) và giữ khung resize của Office. Tab không hiện được che bằng DWM cloak
  qua add-in (chuyển tab tức thì, không nháy, taskbar chỉ một nút mỗi nhóm).
- **Nhiều nhóm mỗi ứng dụng**: kéo tab ra khỏi dải tạo nhóm mới; kéo tab hoặc **cả nhóm**
  (bằng vùng trống của dải hoặc thanh tiêu đề Office) thả lên dải khác thì gộp; "Gộp tất cả".
- Ctrl+Tab / Ctrl+Shift+Tab trong nhóm (để lại cho Office khi nhóm một tab hoặc đang trong
  bảng Word); thẻ xem trước khi rê chuột (DWM thumbnail); nút `+` mở tài liệu mới vào đúng nhóm.
- Đóng tab: tab không hiện mà không có gì để lưu thì đóng ngầm; Excel đóng qua COM khi còn
  workbook khác, `WM_CLOSE` cho workbook cuối (không để lại vỏ "Excel" rỗng).
- Tạm dừng dải PowerPoint khi trình chiếu; khôi phục khi thoát.
- **Bộ cài `OffTab-Setup.exe`** (một file, build bằng `scripts/build-release.ps1`): giao diện
  Windows 11 (Mica, sáng/tối theo Windows) để cài/cập nhật, bật/tắt OffTab và từng app, gỡ;
  không cần Admin, cập nhật không bắt đóng Office; lối tắt Start menu và mục Installed apps.
  Dòng lệnh: `--install --yes`, `--uninstall --yes`, `--enable`/`--disable [--app …]`, `--check`
  (exe không có console: gọi bằng `Start-Process … -Wait` để lấy mã thoát).
- **Xoá thông tin cá nhân khi lưu** (tuỳ chọn, mặc định tắt; công tắc trong bảng điều khiển của
  `OffTab-Setup.exe`): trước mỗi lần Word/Excel/PowerPoint lưu, add-in bật tuỳ chọn có sẵn của
  Office "xoá thông tin cá nhân khỏi thuộc tính khi lưu" (Author, Last saved by…) và xoá chữ
  Title, Subject, Tags, Comments, Category, Manager, Company. Không đụng thuộc tính tuỳ chỉnh (nhãn
  bảo mật). Cài đặt là file cờ `%LOCALAPPDATA%\OffTab\strip-properties.on`, vì Office bản
  Click-to-Run không cho add-in thấy `HKCU\Software\OffTab`. Ngày tạo/lưu và "Program name" do
  Office ghi ở mỗi lần lưu nên vẫn còn.
- Lưới an toàn: `--restore-all` (dừng host đang chạy trước rồi khôi phục cửa sổ), add-in tự
  gỡ cloak khi host chết, `state.json` ghi orphan.

## Kiểm thử

- 259 test đơn vị (`cargo test --workspace`: core 107, host 97, add-in 7, setup 48);
  `cargo clippy --all-targets` và `cargo fmt --check` sạch.
- Bảng kiểm tay 7 mục trên Word, Excel, PowerPoint thật:
  [`docs/kiem-thu/bang-kiem-2026-12-09.md`](kiem-thu/bang-kiem-2026-12-09.md) — đạt, một
  ghi chú chưa tái hiện được (Ctrl+P trong Word không phản hồi 2 lần đầu).
- Đo hiệu năng trên Word thật (2026-12-09): host rảnh ~0% CPU, ~27 MB RAM; chuyển tab
  ~16 ms tới khi tài liệu hiện; kéo tài liệu bằng thanh tiêu đề ~5–6% CPU của host.
- Rê chuột ngoài Office (2026-12-10): trước đây host nghe sự kiện "đổi vị trí/đổi tên" của mọi
  ứng dụng, mà Windows phát chúng cho từng bước di chuyển con trỏ (~130 lần/giây khi rê chuột,
  đo thật) → host tốn 2,9% một nhân chỉ để bỏ qua. Giờ hai sự kiện đó chỉ móc theo từng tiến
  trình Office (có cửa sổ đang quản lý hoặc add-in đang kết nối); hiện/ẩn/đóng và đổi cửa sổ
  trước vẫn nghe toàn máy để thấy Office mới mở. Đo lại: rê chuột ngoài Office 0,00%; 1000 sự
  kiện/giây từ cửa sổ không phải Office 0 ms (trước 656 ms mỗi 20 giây). Rê chuột trên chính
  Word vẫn đến host (sự kiện con trỏ thuộc tiến trình Word), bị lọc ngay.

- Bộ cài: [`docs/kiem-thu/bang-kiem-setup-2026-12-09.md`](kiem-thu/bang-kiem-setup-2026-12-09.md)
  — dòng lệnh đạt 11/11 (cả cập nhật và tắt khi Word đang mở); bấm thật trên cửa sổ đạt 9/9
  (công tắc, tắt tổng, gỡ, cài, Installed apps, Alt+F4), một lần gạt công tắc lệch registry
  chưa tái hiện được. `cargo build --release` của `offtab-setup` cần payload: chạy script build trước.
## Cấu trúc mã host

`crates/offtab-host/src/app/` (logic, theo mối quan tâm): `adoption`, `window_events`,
`drag`, `closing`, `slideshow`, `ipc_events`, `tests`; `mod.rs` giữ trạng thái `App`,
đồng bộ nhóm và xử lý thông điệp từ dải tab.

`crates/offtab-host/src/frame/` (cửa sổ dải tab): `wndproc` (phân phối thông điệp),
`input` (chuột, timer, đổi kích thước), `group_move`, `clicks`, `doc_sync`, `tests`;
`mod.rs` giữ `Frame` và trạng thái hiển thị. Vẽ ở `render.rs` (Direct2D), thẻ xem trước ở
`preview.rs`.

## Đã sửa sau bảng kiểm 2026-12-09 (đã kiểm trên Office thật)

- Tên tab không đổi sau Save As (Word, Excel) — `152dcae`.
- `--restore-all` khi host còn sống: giờ yêu cầu host thoát (host trả mọi cửa sổ) rồi mới
  khôi phục phần còn sót — `c0a5fbd`.
- Kéo tab khi một ứng dụng khác (Chrome) đang ở trước: nhóm đang kéo nằm dưới ứng dụng đó
  cho tới khi thả chuột; giờ luôn nằm trên (trừ cửa sổ luôn-trên-cùng) — `ac13d50`.
- Không còn vỏ "Excel" xám rỗng khi đóng nhanh nhiều workbook — `b5f861e`.

## Còn mở

Không còn lỗi nào đã biết. Ctrl+P trong Word "không phản hồi" (bảng kiểm 2026-12-09) không
phải lỗi của OffTab: xem ghi chú mục 3 trong `kiem-thu/bang-kiem-2026-12-09.md`.

Cố ý không làm: khi host thoát (do `--restore-all` hay do lỗi), add-in trong Office đang mở
không bật lại host cho phiên đó; mở lại Office là có dải tab. Tự bật lại sẽ phá ý nghĩa của nút
thoát hiểm và có thể lặp vô hạn nếu host lỗi ngay khi khởi động.

## Phán quyết lúc dựng mốc 0–6 (lịch sử)

Ghi lại quyết định lúc dựng; vài điều đã đổi sau đó: host không còn bỏ thanh tiêu đề hay
đổi style cửa sổ Office (shell mode), mô hình tab đã khóa theo `GroupId`, và đóng tab Excel có
lúc đi qua COM. R8/R14 vẫn là cách `--restore-all` cứu cửa sổ.

Ledger đầy đủ ở `.superpowers/sdd/2026-12-06-offtab-host/progress.md` (bị
gitignore). Những phán quyết còn hiệu lực cho các task sau:

### Về Task 6 (đọc trước khi làm tiếp)

- **R21** — mục Files của Task 6 thiếu `app.rs`. `AppKind` phải thêm
  `PartialOrd, Ord` để làm khoá `BTreeMap`. Dùng `derive`, đừng viết tay: thứ tự
  dẫn xuất trùng thứ tự khai báo enum = thứ tự `AppKind::ALL`.
- **R22** — `restore_orphans` phải kiểm **ba** điều trước khi ghi: `IsWindow`,
  class là class Office, **và** `style::needs_restore(get_styles(hwnd))`. Kế
  hoạch chỉ yêu cầu hai điều đầu, **chưa đủ**: Windows tái dùng giá trị `HWND`,
  nên một orphan cũ có thể trỏ tới một cửa sổ Office *khác* mà host chưa từng
  quản lý — ghi style cũ lên đó là làm hỏng cửa sổ lành bằng chính mã đi cứu.
  Đã đo được Word tái dùng cửa sổ `OpusApp` ẩn của nó cho tài liệu mới, nên
  chuyện tái dùng handle không phải giả thuyết.
- **R23** — `main` nạp state, gọi `restore_orphans`, và nếu danh sách orphan có
  thay đổi thì `save` **ngay**, trước khi phân tích tham số, để cả lần chạy trần
  cũng dọn được. Lỗi `save` in stderr, không làm hỏng lần chạy.

### Về Task 7 và 10

- **R2 (quan trọng nhất)** — Task 7 nói tạo frame bằng `WS_POPUP | WS_CLIPCHILDREN`.
  **Đừng.** Task 10 đòi frame tham gia Aero Snap, Win+Mũi tên, Snap Layouts và
  Alt+Space; Windows không cho một cửa sổ `WS_POPUP` thiếu
  `WS_THICKFRAME`/`WS_MAXIMIZEBOX` làm những việc đó, kể cả khi `WM_NCHITTEST`
  trả đúng. Tạo frame bằng `WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN`, rồi khử phần
  non-client bằng `WM_NCCALCSIZE` trả vùng client bằng toàn bộ cửa sổ. Spec §7.2
  ràng buộc *kết quả*, không ràng buộc style bit.
  Ràng buộc "không bỏ `WS_POPUP`" trong Global Constraints áp cho **cửa sổ tài
  liệu Office**, không áp cho frame của mình.
- **R12** — `strip_w` là bề rộng toàn dải ở cả `tab_width` và `hit_test`;
  `tab_width` tự trừ `scale(4 * BUTTON_W_DIP, dpi)` (ba nút cửa sổ + nút `+`).
- **R13** — nút `+` rộng `BUTTON_W_DIP`, nằm ngay bên phải tab cuối, bị kẹp sao
  cho mép phải không vượt quá chỗ bắt đầu vùng ba nút cửa sổ.

### Về Task 8 (lọc cửa sổ) — dựa trên phép đo thật, không phải suy luận

Đo trên máy làm việc, 4 cửa sổ `OpusApp` cùng lúc:

- **`owner_is_null` và kích thước vô dụng để lọc.** Cả bốn cửa sổ (2 tài liệu
  thật + 2 cửa sổ ẩn nội bộ của Word) đều `owner = NULL` và cùng `1453x837`.
  Cửa sổ thu nhỏ còn có rect vô nghĩa (`-16000,-16000 157x25`). Chỉ `visible`
  phân biệt được. Đừng dựa vào `width/height` trong `WindowFacts`.
- **"Title rỗng" không đủ** để nhận diện cửa sổ nội bộ: một cửa sổ ẩn có title
  đúng bằng `"Word"`, một cái khác title rỗng.
- **Word tái dùng cửa sổ ẩn cho tài liệu mới.** Đừng loại cửa sổ ẩn ra khỏi theo
  dõi vĩnh viễn; nhận tab theo `EVENT_OBJECT_SHOW` là đúng cách.
- **Cửa sổ Word thật KHÔNG có `WS_POPUP`** (style đo được `0x17CF0000`, ex
  `0x110` = `WS_EX_WINDOWEDGE|WS_EX_ACCEPTFILES`, không `WS_EX_APPWINDOW`). Nên
  ràng buộc "giữ nguyên `WS_POPUP`" là vô nghĩa với Word — phần đúng của nó là:
  giữ `WS_SYSMENU`, và **không tự thêm** `WS_POPUP`. Fixture
  `typical_word_window()` trong `style.rs` vì vậy không giống cửa sổ Word thật ở
  bit POPUP — nêu cho review toàn nhánh.

### Về style

- **R8** — `default_restored` thêm lại `WS_CAPTION | WS_THICKFRAME | WS_SYSMENU |
  WS_MINIMIZEBOX | WS_MAXIMIZEBOX` và **chỉ** `WS_EX_WINDOWEDGE | WS_EX_APPWINDOW`
  cho ex-style. **Không** `WS_EX_CLIENTEDGE`: đó là viền lõm 3D mà khung Office
  chưa từng có, thêm vào là cho cửa sổ vừa cứu một diện mạo sai.
- **R14** — nhưng **có** giữ `WS_EX_APPWINDOW`, khác với CLIENTEDGE: nó không
  nhìn thấy được và là bảo đảm ở mức style rằng cửa sổ có nút trên taskbar. Ở
  đúng đường đã mất hết bản ghi gốc, việc người dùng tìm lại được cửa sổ quan
  trọng hơn trung thực từng bit.
- **R6** — không khai báo `WS_EX_DLGMODALFRAME`; không chỗ nào dùng.

### Về mô hình tab (Task 5, đã xong — các task sau phải tôn trọng)

- **R16** — `display_titles` trả **mọi** tab trong nhóm (cả `Attached` lẫn
  `Detached`); hậu tố `:N` chỉ thêm khi `path` là `Some` và trùng tab trước.
- **R17** — `activate(hwnd) -> bool`. Trên tab `Detached` trả `false` và không
  đổi `active`; muốn gắn lại thì dùng `reattach`.
- **R18** — `add` bất biến theo `hwnd`: không làm gì nếu đã có tab với `hwnd` đó
  ở bất kỳ nhóm nào. (Hai đường cùng nhận cửa sổ: quét lúc khởi động ở Task 8 và
  WinEvent ở Task 11.)
- **R19** — `apps()` trả theo thứ tự `AppKind::ALL`.
- **R10** — `restore_all() -> Outcome { restored, failed }`, không phải `usize`.

### Về quy trình

- **R5** — ràng buộc "core không đụng Win32" được kiểm bằng
  `cargo tree -p offtab-core | Select-String windows` ở **Task 6** (task duy nhất
  thêm dependency vào core) và lại một lần ở review toàn nhánh.
- Mỗi phán quyết thêm hành vi thì dispatch **phải** nêu luôn test ghim nó. Bỏ
  quy tắc này ở Task 4 đã làm mất một fix round: hai phán quyết R12/R13 không có
  test nào ghim.

## Lưới an toàn khi chạy thử (thiết kế §10) — còn hiệu lực

1. `--restore-all` phải chạy được **trước** mỗi lần chạy thử. Đã xong và đã kiểm
   tay ĐẠT.
2. Chỉ dùng tài liệu bỏ đi trong `%LOCALAPPDATA%\OffTab\sandbox\` khi thử. Host cài thật
   chạy `--from-addin` và quản lý mọi tài liệu; `--sandbox-only` chỉ để phát triển.
3. **Hỏi người dùng trước mỗi lần cần đóng Word hoặc cần Word không còn tài liệu
   nào mở.**

Không bao giờ `SetParent`, đổi owner, hay `AttachThreadInput` cửa sổ tài liệu
Office — spike đã chứng minh mỗi cái đều âm thầm giết hộp thoại modal của Word.
Đóng tab chỉ nhờ Office đóng (`WM_CLOSE`, hoặc COM `Workbook.Close` cho Excel khi còn
workbook khác) — không bao giờ phá cửa sổ.
