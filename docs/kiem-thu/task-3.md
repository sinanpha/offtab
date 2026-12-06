# Kiểm tay Task 3 — `offtab.exe --restore-all`

Ngày 2026-12-06, trên máy làm việc thật của tác giả. Người dùng đã lưu hai tài
liệu thật đang mở trước khi chạy.

## Cách đo

Probe read-only bằng `EnumWindows`, chỉ đọc `GWL_STYLE`, `GWL_EXSTYLE`,
`GetWindowRect`, tiêu đề và `IsWindowVisible` — không sửa gì.

## Thiết lập

Mở `D:\Code\offtab-spike\sandbox\SPIKE_A.docx` (tài liệu bỏ đi). Word lúc đó
đang mở hai tài liệu thật của người dùng.

**Ghi nhận:** Word **tái dùng** cửa sổ `OpusApp` ẩn sẵn có (`hwnd=0x108AC`) cho
tài liệu mới, thay vì tạo cửa sổ mới. Quan trọng cho Task 8.

## Bước 1 — cố tình làm hỏng

`offtab-spike.exe --glue --no-attach --only=SPIKE_` (pid 5392).

| hwnd | vis | CAPTION | THICK | MIN | MAX | SYSMENU | tiêu đề |
|---|---|---|---|---|---|---|---|
| 0x108AC | Y | **False** | **False** | **False** | **False** | True | `SPIKE_A - Compatibility Mode - Word` |
| 0x108D6 | Y | True | True | True | True | True | `Mẫu văn bản ... - Word` |
| 0x10902 | n | True | True | True | True | True | *(rỗng)* |
| 0x1083C | Y | True | True | True | True | True | `CV_giam_gia_Dong_Da - Word` |

Bộ lọc `--only=SPIKE_` chạy đúng: chỉ một cửa sổ bị bỏ caption, hai tài liệu
thật không bị chạm.

## Bước 2 — giả lập host chết

`Stop-Process -Id 5392 -Force`. Cửa sổ **vẫn cụt đầu** sau khi spike chết —
đúng kịch bản mà `--restore-all` phải cứu.

## Bước 3 — chạy nút thoát hiểm

```
> cargo run -q -p offtab-host -- --restore-all
tìm thấy 4 cửa sổ Office
đã khôi phục: SPIKE_A  -  Compatibility Mode - Word
đã khôi phục 1 cửa sổ
exit code = 0
```

| hwnd | vis | CAPTION | THICK | MIN | MAX | SYSMENU | APPWIN |
|---|---|---|---|---|---|---|---|
| 0x108AC | Y | **True** | **True** | **True** | **True** | True | True |
| 0x108D6 | Y | True | True | True | True | True | False |
| 0x10902 | n | True | True | True | True | True | False |
| 0x1083C | Y | True | True | True | True | True | False |

## Kết luận: ĐẠT

- Quét thấy đủ 4 cửa sổ (không mù).
- Cứu đúng 1 cửa sổ cần cứu, **bỏ qua** 3 cửa sổ lành — không chạm tài liệu thật.
- Cửa sổ được cứu lấy lại thanh tiêu đề, viền kéo, nút thu nhỏ/phóng to.
- `WS_SYSMENU` giữ nguyên suốt quá trình.
- Thoát mã 0.

## Khác biệt đã ghi nhận

Cửa sổ được cứu có `WS_EX_APPWINDOW`, ba cửa sổ Word tự nhiên thì không. Đây là
`default_restored` chủ ý thêm vào — xem Ruling R14 trong ledger.

Chưa đo: đường thất bại (cần Word chạy quyền admin mà offtab thì không, để UIPI
chặn lệnh ghi style). Đã đọc mã và xác nhận đúng, chưa chạy thật.

Tài liệu `SPIKE_A.docx` còn mở trong Word sau khi kiểm; không sửa gì nên đóng
lúc nào cũng được.
