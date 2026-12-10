# Bảng kiểm OffTab Setup 0.2.0 — 2026-12-09

Bản thử: `dist\OffTab-Setup.exe`, 2,30 MB, SHA-256
`A1F2E0432C8E3816DC8C8C0F9845F165B2B6015FB9AAC9CD5AC05AFCAEB6A05F`, build bằng
`scripts/build-release.ps1`. Máy: Windows 11, Microsoft 365 64-bit (16.0.20625.20174), màn chính
200%. Phần dòng lệnh thử lúc máy khoá màn hình; phần bấm giao diện thử sáng 2026-12-10 khi máy rảnh
(bản build lại từ `main` 95a05e7, cùng mã).

## Dòng lệnh (chạy bằng `Start-Process … -NoNewWindow -Wait -PassThru`)

| # | Bước | Kết quả |
|---|---|---|
| 1 | `--install --yes` đè bản 0.1.0 (Office đóng) | **Đạt** — mã thoát 0; `DisplayVersion` 0.2.0, `DisplayIcon`, `EstimatedSize` 3454, `QuietUninstallString` đúng; lối tắt Start menu có; `LoadBehavior` 3/3/3 |
| 2 | `--disable --app excel` | **Đạt** — Word=3 Excel=0 PowerPoint=3 |
| 3 | `--disable` | **Đạt** — 0/0/0, `Enabled`=0 |
| 4 | `--enable` | **Đạt** — trả đúng lựa chọn đã nhớ: 3/0/3, `Enabled`=1 |
| 5 | `--enable --app excel` | **Đạt** — 3/3/3 |
| 6 | `--bogus` | **Đạt** — báo "tham số không hợp lệ", in cách dùng, mã thoát 2 |
| 7 | `bin\offtab-setup.exe --uninstall --yes` (chính bản đã cài, như Installed apps gọi) | **Đạt** — khoá Uninstall, Addins, `Software\OffTab`, lối tắt đều mất ngay; `bin\` mất; `state.json` mất; thư mục `sandbox\` giữ nguyên |
| 8 | Cài lại `--install --yes` | **Đạt** — 0.2.0, 3/3/3 |
| 9 | `--install --yes` khi **Word đang mở** (giữ `offtab_addin.dll`, host đang chạy) | **Đạt** — không lỗi, không bắt đóng Word; `offtab.exe.old-*` và `offtab_addin.dll.old-*` được tạo; Word chạy tiếp |
| 10 | `--disable` khi Word đang mở | **Đạt** — host thoát, hai cửa sổ Word hết cloak (về bình thường) ngay |
| 11 | `--enable` | **Đạt** — 3/3/3 |

## Giao diện (đã kiểm khi làm, ngoài máy khoá)

- Ảnh vẽ ra file của mọi màn hình ở nền sáng và tối (không đổi theme Windows):
  trang Cài đặt, Đang cài, Cài lỗi, Cài xong, Không có Office, Thiếu payload, Điều khiển (có/không
  bản mới, tắt tổng, chờ mở lại), Đang làm, Xác nhận gỡ, Đang gỡ, Đã gỡ, Lỗi — đúng phong cách
  Windows 11 (thẻ, công tắc, nút màu nhấn, thanh tiêu đề tự vẽ).
- Cửa sổ thật (bản debug, payload rỗng): cỡ đúng ở 200%, Mica Alt + chế độ tối + bo góc (đọc lại
  thuộc tính DWM), một phiên bản duy nhất, đóng bằng `WM_CLOSE`.

## Bấm thật trên cửa sổ (2026-12-10, chuột/phím giả lập, chỉ khi máy rảnh ≥ 60 s)

| # | Bước | Kết quả |
|---|---|---|
| G1 | Cửa sổ mở từ Start menu, thu nhỏ rồi mở lại | **Đạt** — trang Điều khiển, thẻ và công tắc đúng kiểu Windows 11 |
| G2 | Gạt công tắc Excel tắt / bật | **Đạt** ở lần 2 và 3 — registry đổi trong 0,2 s, nhớ lựa chọn, hiện "Có hiệu lực khi mở lại Excel". **Lần 1 (ghi chú):** giao diện hiện Excel "Tắt" nhưng registry và lựa chọn nhớ không đổi; thử lại đúng các bước (thu nhỏ, mở lại, bấm) không tái hiện được |
| G3 | Gạt công tắc tổng tắt rồi bật | **Đạt** — 0/0/0, `Enabled`=0, công tắc từng app mờ theo lựa chọn nhớ; bật lại 3/3/3, nhắc "Mở lại Word, Excel, PowerPoint…" (lúc thử Word đã đóng) |
| G4 | Nút ─ | **Đạt** — cửa sổ thu nhỏ |
| G5 | Gỡ OffTab → hộp xác nhận → Gỡ | **Đạt** — không hiện cửa sổ console nào; "Đã gỡ OffTab" không kèm cảnh báo sai; khoá Uninstall, Addins, `Software\OffTab`, lối tắt mất |
| G6 | Đóng sau khi gỡ | **Đạt** — `bin\` bị xoá sau khi cửa sổ đóng, tiến trình phụ tự thoát, chỉ còn `sandbox\` |
| G7 | Mở `dist\OffTab-Setup.exe` → Cài đặt → Xong | **Đạt** — trang cài hiện đúng Office 64-bit và 3 app; 0.2.0, 3/3/3, lối tắt có; Xong về trang Điều khiển |
| G8 | Lệnh của Settings → Installed apps (`offtab-setup.exe --uninstall`) → Huỷ | **Đạt** — mở thẳng hộp xác nhận; Huỷ về trang Điều khiển, không gỡ gì |
| G9 | Alt+F4; lệnh đóng của taskbar (`SC_CLOSE`) | **Đạt** — cả hai đóng cửa sổ (dù không có `WS_SYSMENU`) |

## Xoá thông tin cá nhân khi lưu (2026-12-10)

Thử trên Office thật bằng phiên Word/Excel/PowerPoint chạy ngầm riêng (không đụng Word đang mở của
người dùng), chỉ với file trong `sandbox\strip-test\`. Gán 8 thuộc tính, lưu lần đầu khi tính năng
tắt, rồi sửa và lưu bằng lệnh Lưu của giao diện (`ExecuteMso("FileSave")`, như Ctrl+S; PowerPoint
không có cửa sổ nên lưu bằng lệnh). Đọc kết quả thẳng từ `docProps/core.xml`, `app.xml` trong file.

| App | Tắt (đối chứng) | Bật |
|---|---|---|
| Word | 9 thuộc tính còn nguyên | Title, Subject, Author, Tags, Comments, Category, Last saved by, Company, Manager đều trống |
| Excel | còn nguyên | đều trống |
| PowerPoint | còn nguyên | đều trống |

- Sự kiện "trước khi lưu" có cả khi lưu bằng lệnh tự động, không riêng Ctrl+S.
- Lỗi tìm ra khi thử: bản đầu lưu cài đặt trong `HKCU\Software\OffTab`, add-in trong Office đọc ra
  lỗi 2 (Office Click-to-Run ảo hoá registry) → đổi sang file cờ trong `%LOCALAPPDATA%\OffTab`.
- Chi phí (Excel chạy ngầm, máy thật): add-in giờ nghe sự kiện của Excel/PowerPoint, nên đo 4000 sự
  kiện sửa ô + chọn ô mỗi lượt, bật/tắt add-in xen kẽ 8 lượt mỗi bên: CPU trung vị 10,82 s (bật) và
  10,92 s (tắt), không phân biệt được với dao động. Lưu 600 lần (150 tắt / 150 bật, lặp hai vòng):
  ~40 ms mỗi lần lưu cả khi bật lẫn tắt, bộ nhớ riêng của Excel đứng yên ~133–135 MB (không rò).
- Chưa thử: bấm công tắc trong cửa sổ setup (có test model/layout/file cờ), AutoSave của OneDrive,
  Office 32-bit, Word tự lưu Normal.dotm khi thoát (nếu Word bắn "trước khi lưu" cho mẫu này thì
  mẫu cũng bị bật tuỳ chọn xoá thông tin cá nhân).

## Chưa thử

- Thu nhỏ/mở lại bằng nút trên thanh tác vụ: máy này dùng dock thay taskbar nên không bấm được nút
  taskbar; đã thử thu nhỏ bằng nút ─ và lệnh đóng `SC_CLOSE` như taskbar gửi.
- Cập nhật bằng nút trong cửa sổ (cần một bản cũ hơn đang cài) và gạt công tắc khi Office đang mở.
- Nhìn Mica bằng mắt người dùng.
- Kéo cửa sổ sang màn hình DPI khác; đổi sáng/tối khi đang mở (người dùng tự đổi).
- Không thử được trên máy này: Office 32-bit, Windows 10.
