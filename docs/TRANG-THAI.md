# OffTab — trạng thái thực thi kế hoạch 1 (mốc 0–3)

Cập nhật 2026-12-06. Nhánh `feat/offtab-host`.

Kế hoạch: [`docs/superpowers/plans/2026-12-06-offtab-host.md`](superpowers/plans/2026-12-06-offtab-host.md)
Thiết kế: [`docs/design/2026-12-06-offtab-design.md`](design/2026-12-06-offtab-design.md)

Chạy theo lối subagent-driven: mỗi task một implementer mới, review sau mỗi task,
fix loop, rồi review toàn nhánh ở cuối.

## Đã xong

| Task | Nội dung | Trạng thái | Commit |
|---|---|---|---|
| 1 | Workspace + `AppKind` | xong, review sạch | `67186d9` |
| 2 | `style.rs` — phép tính style | xong, review sạch (1 fix round) | `..0858b0f` |
| 3 | `offtab.exe --restore-all` | xong, review sạch (1 fix round) + **kiểm tay ĐẠT** | `..7022c61` |
| 4 | `layout.rs` — hình học, hit test | xong, review sạch (2 fix round) | `..cbd070d` |
| 5 | `model.rs` — mô hình tab | xong, review **Approved** | `73d7fd3` |
| 6 | `state.rs` + `paths.rs` + `restore_orphans` | xong + **kiểm tay ĐẠT** | `f72364a` |
| 7 | `frame.rs` + `render.rs` + `--demo` | code xong + smoke test ĐẠT (chờ kiểm tay hiển thị/DPI) | `54aa45b` |
| 8 | `filter.rs` + `adopt.rs` + `win/process.rs` + `--sandbox-only` | code xong (chờ kiểm tay Step 7–8 + bảng kiểm 7 mục trên Word thật) | `89deaff` |
| 9 | `app.rs` — chuyển tab, đóng tab (`WM_CLOSE`), nút `+` | code xong (chờ kiểm tay Step 4–5 với 3 file sandbox) | `65c8a5c` |
| 10 | `nonclient.rs` — thanh tiêu đề thay thế, Snap, thu nhỏ/khôi phục, DPI/màn hình | code xong + smoke test ĐẠT (chờ kiểm tay `--demo` & Word thật) | `124e6da` |
| 11 | `watch.rs` — theo dõi vòng đời cửa sổ bằng `WinEventHook` | code xong (chờ kiểm tay Step 5–6 trên Word thật) | `d0e4f01` |
| 12 | Tách và nhập lại (`WM_RBUTTONUP`, `detached_paths`, tab mờ) | code xong + smoke test `--demo` ĐẠT (chờ kiểm tay Step 5–6) | `3a80905` |
| 13 | Excel & PowerPoint, tạm dừng khi trình chiếu, build release 2 bitness | code xong + **build release `x86_64` & `i686` ĐẠT** (chờ kiểm tay 3 app thật) | `2b01674` |

97 test xanh (74 core + 23 host), `cargo fmt --check` sạch, `cargo build --release` xanh cả `x86_64` (545 KB) và `i686` (446 KB), `cargo tree -p offtab-core` không kéo `windows`, kiểm toán cấm API (`SetParent`, `GWLP_HWNDPARENT`, `AttachThreadInput`, `RegisterHotKey`, `WH_KEYBOARD_LL`, `TerminateProcess`, `WM_DESTROY`) sạch 0 dòng.

Kết quả kiểm tay Task 3: [`docs/kiem-thu/task-3.md`](kiem-thu/task-3.md).

## Điểm tiếp tục

**Toàn bộ mã Kế hoạch 1 (13 / 13 task, mốc 0–3) đã hoàn tất.**

Việc cần làm tiếp theo trước khi viết **Kế hoạch 2 (COM add-in DLL + named pipe)**:
1. Kiểm tay đầy đủ trên 3 ứng dụng Office thật bằng 6 file sandbox đã tạo sẵn trong `%LOCALAPPDATA%\OffTab\sandbox\` (`OFFTAB_SANDBOX_{1,2,3}.docx`, `OFFTAB_SANDBOX_{1,2}.xlsx`, `OFFTAB_SANDBOX_1.pptx`), chạy bảng kiểm 7 mục (Ctrl+H, F12, Ctrl+P, Insert Table, gõ tiếng Việt, đóng khi chưa lưu, `--restore-all`) + PowerPoint trình chiếu F5/Esc, ghi kết quả vào `docs/kiem-thu/`.
2. Dùng thử thực tế vài ngày để chốt phần dán hướng C theo thiết kế §12, rồi mới mở Kế hoạch 2.

## Phán quyết đã ra (không có trong kế hoạch)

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
2. Chỉ dùng tài liệu bỏ đi. Từ Task 8, host chỉ quản lý cửa sổ có đường dẫn dưới
   `%LOCALAPPDATA%\OffTab\sandbox\` (cờ `--sandbox-only`).
3. **Hỏi người dùng trước mỗi lần cần đóng Word hoặc cần Word không còn tài liệu
   nào mở.**

Không bao giờ `SetParent`, đổi owner, hay `AttachThreadInput` cửa sổ tài liệu
Office — spike đã chứng minh mỗi cái đều âm thầm giết hộp thoại modal của Word.
Đóng tab chỉ gửi `WM_CLOSE`.
