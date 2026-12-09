# Bảng kiểm OffTab Setup 0.2.0 — 2026-12-09

Bản thử: `dist\OffTab-Setup.exe`, 2,30 MB, SHA-256
`A1F2E0432C8E3816DC8C8C0F9845F165B2B6015FB9AAC9CD5AC05AFCAEB6A05F`, build bằng
`scripts/build-release.ps1`. Máy: Windows 11, Microsoft 365 64-bit (16.0.20625.20174), màn chính
200%. Lúc thử máy đang **khoá màn hình**, nên phần bấm giao diện chưa thử được (xem cuối).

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

## Chưa thử (cần màn hình mở khoá, máy rảnh)

- Bấm Cập nhật / công tắc / Gỡ trong cửa sổ thật; gỡ từ Start menu và từ Settings → Installed apps
  (mở thẳng hộp xác nhận); `.old-*` được dọn ở lần mở setup sau.
- Nhìn Mica bằng mắt; Alt+F4; bấm nút trên taskbar để thu nhỏ (cửa sổ không có `WS_SYSMENU`).
- Kéo cửa sổ sang màn hình DPI khác; đổi sáng/tối khi đang mở (người dùng tự đổi).
- Không thử được trên máy này: Office 32-bit, Windows 10.
