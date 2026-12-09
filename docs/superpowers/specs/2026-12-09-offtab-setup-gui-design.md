# OffTab Setup có giao diện — một file cài đặt, bật/tắt và gỡ, kiểu Windows 11

**Ngày:** 2026-12-09
**Trạng thái:** Bản nháp, chờ người dùng duyệt

## 1. Mục đích và lý do

OffTab sẽ được gửi cho nhiều người cài. Hôm nay `offtab-setup.exe` chạy trong cửa sổ dòng lệnh
đen, hỏi `[Y/n]`, và cần ba file nằm chung thư mục (`offtab-setup.exe`, `offtab.exe`,
`offtab_addin*.dll`). Người không rành máy tính sẽ không dùng được. Không có cách bật/tắt OffTab
nào ngoài gỡ hẳn.

Cần: **một file `OffTab-Setup.exe`** có giao diện giống app có sẵn của Windows 11 (học theo
WinDock, `D:\Code\windock`), làm được ba việc: **cài đặt** (và cập nhật), **bật/tắt** OffTab
khi muốn, **gỡ** sạch.

## 2. Mục tiêu, không làm, và điều không được xảy ra

### Mục tiêu
- Một file exe tự chứa mọi thứ: host `offtab.exe`, add-in 64-bit và 32-bit. Gửi một file là đủ.
- Mở file trên máy chưa cài → trang **Cài đặt**. Mở trên máy đã cài (hoặc từ Start menu) →
  trang **Điều khiển**: bật/tắt OffTab, bật/tắt từng app (Word, Excel, PowerPoint), gỡ.
- Mở bản mới hơn trên máy đã cài bản cũ → trang Điều khiển có nút **Cập nhật**.
- Giao diện Windows 11 Fluent như WinDock: Mica, chữ Segoe UI Variable, thẻ cài đặt (settings
  card), công tắc (ToggleSwitch), nút nhấn màu nhấn (accent) của hệ thống.
- Lối tắt "OffTab" trong Start menu; mục OffTab trong Settings → Installed apps (đã có) mở
  bước gỡ có giao diện.
- Giữ chế độ dòng lệnh cho cài tự động: `--install --yes`, `--uninstall --yes`, `--check`.

### Không làm (bản này)
- Ký số Authenticode (SmartScreen vẫn cảnh báo; việc mua chứng chỉ là việc riêng).
- Tự cập nhật qua mạng, gửi thống kê, bất kỳ kết nối mạng nào.
- Icon ở khay hệ thống, chạy nền, tự khởi động cùng Windows (trái cam kết "đóng Office là OffTab
  thoát hẳn").
- Cài cho mọi tài khoản trên máy (per-machine), MSI/MSIX, triển khai bằng Group Policy.
- Giao diện tiếng Anh (chuỗi chữ gom một chỗ để thêm sau).
- Bật OffTab ngay trong Office đang mở (xem §5.3, có thể làm sau).

### Điều không được xảy ra
- Mất hay kẹt cửa sổ Office của người dùng (ẩn, cloak, mất thanh tiêu đề) khi tắt, cập nhật,
  gỡ, kể cả khi Office đang mở.
- Đòi quyền Admin, hay hộp UAC.
- Bắt người dùng đóng Office mới cập nhật được.
- Để lại rác sau khi gỡ: khoá registry, file trong `%LOCALAPPDATA%\OffTab\bin`, lối tắt.
- Cửa sổ dòng lệnh đen chớp lên khi mở bằng chuột đôi.
- Chữ mờ hay lệch ở 100%/125%/150%/200% và khi kéo giữa hai màn hình khác DPI.

## 3. Ràng buộc
- Chỉ ghi vào `HKCU` và `%LOCALAPPDATA%\OffTab`, `%APPDATA%\Microsoft\Windows\Start Menu`.
- Rust, `windows` 0.62, build offline từ cache cargo. WinDock dùng `tiny-skia` (đã có trong
  cache) cho vẽ và DirectWrite cho chữ.
- Office 64-bit và 32-bit (Click-to-Run và MSI), Office 2016 trở lên — phần dò Office ở
  `detect.rs` đã làm việc này.
- Quy tắc an toàn có sẵn: luôn trả cửa sổ Office (`offtab.exe --restore-all`, nay dừng host đang
  chạy trước) **trước** khi xoá file hay tắt add-in.
- Per-Monitor DPI Aware V2.

## 4. Các cách đã cân nhắc

1. **Viết trong Rust, nâng cấp `offtab-setup` (đã chọn).** Một exe nhúng sẵn payload, vừa là bộ
   cài vừa là bảng điều khiển; giao diện vẽ tay theo cách WinDock (Mica + tiny-skia + DirectWrite);
   dùng lại `detect.rs`, `registry.rs`. Đổi lại: tự viết phần giao diện (vài trăm dòng, phần lớn
   chép và rút gọn từ WinDock).
2. **Inno Setup + app nhỏ để bật/tắt.** Trình cài quen thuộc, lo phần gỡ, nhưng thêm công cụ build
   ngoài Rust, giao diện chung chung, và vẫn phải viết riêng màn bật/tắt — hai thứ để bảo trì.
3. **MSI/MSIX.** Hợp triển khai doanh nghiệp; MSIX khó đăng ký COM add-in theo tài khoản, MSI nặng.
   Bỏ.

Người dùng chọn cách 1 và chọn học giao diện theo WinDock.

## 5. Thiết kế

### 5.1 Một file, ba trạng thái
Khi mở (không tham số), `OffTab-Setup.exe` đọc trạng thái máy rồi chọn trang:

| Máy | Trang |
|---|---|
| Không có Office hỗ trợ | Trang Cài đặt, nút Cài đặt bị khoá, giải thích vì sao |
| Chưa cài OffTab | Trang Cài đặt |
| Đã cài, cùng phiên bản hoặc mới hơn bản đang mở | Trang Điều khiển |
| Đã cài bản cũ hơn bản đang mở | Trang Điều khiển + dải "Có bản mới x.y.z" với nút Cập nhật |

"Đã cài" = có khoá Uninstall `HKCU\…\Uninstall\OffTab` và file `bin\offtab.exe`. Phiên bản lấy
từ `DisplayVersion` (đã ghi) so với phiên bản biên dịch vào exe.

Chỉ một cửa sổ OffTab Setup mở một lúc (mutex có tên): mở lần hai thì đưa cửa sổ đang có lên
trước. Trang Điều khiển đọc lại trạng thái máy mỗi khi cửa sổ được kích hoạt.

### 5.2 Giao diện (sketch)

Cửa sổ cỡ cố định khoảng 560 × 600 logical px, không phóng to, có nút thu nhỏ và đóng.

Trang Cài đặt:
```
┌──────────────────────────────────────────────── ─  ✕ ┐
│ [icon] OffTab                                        │
│                                                      │
│            [icon lớn]                                │
│        Thanh tab kiểu Chrome cho Office              │
│                                                      │
│  ┌ Office trên máy này ───────────────────────────┐ │
│  │ Microsoft 365 · 64-bit                          │ │
│  │ Word · Excel · PowerPoint                       │ │
│  └─────────────────────────────────────────────────┘ │
│  Không cần quyền quản trị. Gỡ bất cứ lúc nào.        │
│                                                      │
│                                   [   Cài đặt   ]   │
└──────────────────────────────────────────────────────┘
```
Sau khi bấm: thanh tiến trình mảnh (không đếm phần trăm giả), rồi "Đã cài xong. Mở Word, Excel
hoặc PowerPoint để thấy thanh tab." và nút **Xong** chuyển sang trang Điều khiển.

Trang Điều khiển:
```
┌──────────────────────────────────────────────── ─  ✕ ┐
│ [icon] OffTab                                        │
│ ┌ Có bản mới 0.3.0                    [Cập nhật] ┐   │  (chỉ khi có)
│                                                      │
│ ┌──────────────────────────────────────────────────┐ │
│ │ [icon] OffTab                          Bật [●══] │ │
│ │        Đang chạy                                 │ │
│ └──────────────────────────────────────────────────┘ │
│ ┌──────────────────────────────────────────────────┐ │
│ │ [W] Word                               Bật [●══] │ │
│ │ [X] Excel                              Bật [●══] │ │
│ │ [P] PowerPoint                         Tắt [══○] │ │
│ │     Có hiệu lực khi mở lại PowerPoint            │ │
│ └──────────────────────────────────────────────────┘ │
│                                                      │
│ Phiên bản 0.2.0                      [ Gỡ OffTab ]   │
└──────────────────────────────────────────────────────┘
```
- Gỡ: hộp xác nhận vẽ trong cửa sổ (ContentDialog kiểu Windows 11): "Gỡ OffTab? Cửa sổ Office
  sẽ trở lại bình thường. Tài liệu không bị ảnh hưởng." [Gỡ] [Huỷ]. Xong → "Đã gỡ OffTab" và
  nút Đóng.
- App không có trên máy thì không hiện dòng của app đó.

Phong cách (lấy từ WinDock, `src/theme.rs`, `src/gfx.rs`, `src/text.rs`, `draw_win11_switch`):
- Nền Mica Alt (`DWMSBT_TABBEDWINDOW`), thẻ (`FILL_CARD` + viền `STROKE_CARD`, bo 4–8 px), chữ
  Segoe UI Variable (Body 14, Subtitle 20 Semibold, Caption 12), icon Segoe Fluent Icons.
- Màu nhấn lấy theo hệ thống; nút chính dùng màu nhấn, nút phụ là nút xám chuẩn.
- **Theo chế độ sáng/tối của Windows** (WinDock chỉ có tối): hai bộ màu, đổi ngay khi người dùng
  đổi chế độ.
- Thanh tiêu đề tự vẽ, cao 32 px, nút ─ và ✕ vẽ theo kiểu Windows 11 (hover đỏ cho ✕).
- Không hoạt ảnh dùng timer; chỉ trạng thái hover/nhấn. Công tắc gạt ngay.

Bàn phím: Tab/Shift+Tab chuyển giữa các điều khiển (có viền focus), Space gạt công tắc, Enter bấm
nút, Esc đóng hộp xác nhận.

### 5.3 Bật / tắt
Nguồn sự thật là giá trị `LoadBehavior` của add-in trong
`HKCU\Software\Microsoft\Office\<App>\Addins\OffTab.Connect` (3 = bật, 0 = tắt).

- **Công tắc OffTab (tổng).**
  - Tắt: dừng host đang chạy (`offtab.exe --restore-all`: host trả mọi cửa sổ rồi thoát), đặt
    `LoadBehavior = 0` cho cả ba app. Lựa chọn từng app được nhớ ở `HKCU\Software\OffTab`
    (`Word`, `Excel`, `PowerPoint` = 0/1) để bật lại đúng như cũ. Có hiệu lực ngay.
  - Bật: đặt `LoadBehavior = 3` cho các app đang chọn. Office đang mở chưa có thanh tab cho tới
    khi mở lại; dòng phụ báo "Mở lại Word, Excel, PowerPoint để thấy thanh tab".
- **Công tắc từng app.** Đặt `LoadBehavior` của app đó. App đang mở giữ trạng thái cũ cho tới khi
  mở lại; dòng phụ dưới app đó báo "Có hiệu lực khi mở lại <App>". Khi công tắc tổng tắt, các
  công tắc app mờ đi và không bấm được.
- **Office tự tắt add-in.** Nếu Office đặt `LoadBehavior = 2` (tắt sau lỗi) hay đưa OffTab vào
  danh sách Disabled Items, dòng của app đó báo "Office đã tắt OffTab sau một lỗi" và công tắc ở
  trạng thái tắt; gạt bật lại thì đặt 3 và xoá khỏi `Resiliency\DisabledItems` của app các giá trị
  có dữ liệu nhị phân chứa đường dẫn DLL của OffTab (UTF-16).
- **Dòng trạng thái.** "Đang chạy" khi có host (cửa sổ `OffTabFrame*` của tiến trình khác),
  "Chưa chạy — sẽ bật khi mở Office" khi bật mà không có host, "Đang tắt" khi tắt.

Để sau (không làm bản này): bật ngay trong Office đang mở bằng
`Application.COMAddIns("OffTab.Connect").Connect = True` qua COM.

### 5.4 Cài đặt và cập nhật
1. Dò Office (`detect.rs`), chọn add-in đúng bitness.
2. Ghi payload vào `%LOCALAPPDATA%\OffTab\bin\`: `offtab.exe`, `offtab_addin.dll`, và chính file
   setup thành `offtab-setup.exe`.
3. **File đang bị khoá** (Office đang mở giữ DLL, host đang chạy giữ exe): đổi tên file cũ thành
   `<tên>.old-<thời điểm>` (Windows cho đổi tên file đang nạp) rồi ghi file mới. Office đang mở
   dùng bản cũ cho tới khi mở lại. Lần chạy sau dọn các file `.old-*` không còn bị khoá. Không bao
   giờ bắt đóng Office.
4. Đăng ký `HKCU` (COM, Addins với `LoadBehavior` theo lựa chọn đã nhớ hoặc 3, mục Uninstall với
   `DisplayName`, `DisplayVersion`, `DisplayIcon`, `Publisher`, `EstimatedSize`,
   `UninstallString = "…\offtab-setup.exe" --uninstall`, `QuietUninstallString` với `--yes`).
5. Tạo lối tắt Start menu `%APPDATA%\Microsoft\Windows\Start Menu\Programs\OffTab.lnk` trỏ tới
   `bin\offtab-setup.exe` (IShellLinkW).
6. Bước nào lỗi: báo lỗi bằng chữ dễ hiểu trên trang, có nút **Thử lại**; không để máy nửa cài
   nửa không (đăng ký registry chỉ sau khi chép file xong).

Cập nhật = cài lại các bước trên, giữ nguyên lựa chọn bật/tắt.

### 5.5 Gỡ
1. Trả cửa sổ Office: `offtab.exe --restore-all`.
2. Xoá khoá `HKCU` (cả view 64 và 32-bit — `unregister_hkcu` đã làm), xoá `HKCU\Software\OffTab`.
3. Xoá lối tắt Start menu.
4. Xoá `bin\` và `state.json`, `trace.*` trong `%LOCALAPPDATA%\OffTab`; xoá thư mục nếu rỗng. File
   đang bị khoá (DLL trong Office đang mở, chính `offtab-setup.exe` đang chạy): đổi tên rồi để một
   tiến trình `cmd` ẩn, tách rời, xoá sau khi setup thoát; DLL còn bị khoá thì để lại thư mục
   `.old` và lần mở Office sau không còn nạp nó (registry đã xoá) — ghi rõ điều này cho builder
   chọn cách dọn chắc chắn nhất.
5. Gọi từ Installed apps (`--uninstall`): mở thẳng hộp xác nhận gỡ.

### 5.6 Dòng lệnh
Exe build ở subsystem `windows` (không có console). Khi có tham số dòng lệnh, gắn vào console của
tiến trình cha (`AttachConsole(ATTACH_PARENT_PROCESS)`) để in kết quả; mã thoát giữ như hiện tại.
- `--install --yes`: cài không giao diện. `--install` không `--yes`: mở giao diện ở trang Cài đặt.
- `--uninstall --yes`: gỡ không giao diện. `--uninstall`: giao diện, hộp xác nhận gỡ.
- `--check`: in môi trường Office.
- `--enable` / `--disable` [`--app word|excel|powerpoint`]: bật/tắt không giao diện.

### 5.7 Build và nhúng payload
- `crates/offtab-setup/build.rs` đọc payload từ thư mục `OFFTAB_PAYLOAD_DIR` (mặc định
  `target/payload/`), nhúng bằng `include_bytes!` qua file sinh trong `OUT_DIR`; thiếu file thì
  build dừng với thông báo rõ ràng.
- Script `scripts/build-release.ps1` (hoặc `cargo xtask dist`): build `offtab-host` và add-in
  x64 (`x86_64-pc-windows-msvc`), add-in x86 (`i686-pc-windows-msvc`, đã cài target), chép vào
  payload, rồi build `offtab-setup` → `dist\OffTab-Setup.exe`.
- Icon ứng dụng nhúng vào exe như WinDock (`build.rs` sinh `.res` từ cùng mã vẽ icon dùng trong
  app), kèm manifest: Per-Monitor V2, Common Controls 6, `asInvoker`.
- Phiên bản: `version` của workspace (`Cargo.toml`), một chỗ duy nhất, dùng cho `DisplayVersion`
  và so sánh cập nhật.

### 5.8 Bố cục mã (`crates/offtab-setup/src/`)
- `main.rs` — đọc tham số, chọn CLI hay giao diện.
- `detect.rs` (có), `registry.rs` (có; thêm đọc/ghi `LoadBehavior`, DisabledItems, lựa chọn đã
  nhớ, Start menu).
- `machine.rs` — đọc trạng thái máy thành một struct (đã cài?, phiên bản, Office, LoadBehavior
  từng app, host đang chạy?) và quyết định trang; không gọi giao diện, có test.
- `install.rs` — cài/cập nhật/gỡ/bật/tắt thành các bước thuần + thực thi; có test cho kế hoạch
  (file khoá → đổi tên, thứ tự bước, lựa chọn đã nhớ).
- `payload.rs` — bytes nhúng.
- `ui/` — `window.rs` (cửa sổ, Mica, DPI, thanh tiêu đề, bàn phím), `theme.rs` (token sáng/tối),
  `gfx.rs`, `text.rs` (chép và rút gọn từ WinDock), `widgets.rs` (thẻ, công tắc, nút, thanh tiến
  trình, hộp xác nhận), `pages.rs` (bố cục từng trang, hình học thuần có test).
- Việc nặng (cài, gỡ, `--restore-all`) chạy ở luồng phụ; luồng giao diện không bao giờ chặn.

### 5.9 Kiểm thử
- Test đơn vị: chọn trang theo trạng thái máy; so sánh phiên bản; kế hoạch cài khi file bị khoá;
  bật/tắt tổng nhớ và trả lại lựa chọn từng app; đọc `LoadBehavior` 0/2/3/thiếu; hình học trang
  ở scale 1.0/1.25/2.0; registry chạy trên khoá gốc thử (`HKCU\Software\OffTabTest\…`) chứ không
  phải khoá thật.
- Thử tay trên máy này: cài mới (sau khi gỡ bản dev), cập nhật khi Word đang mở, tắt/bật khi Word
  đang mở, gỡ khi Word đang mở, gỡ từ Installed apps, chế độ sáng/tối, 200% và 125%.
- Không thử được ở đây: Office 32-bit, Windows 10. Ghi rõ trong báo cáo.

## 6. Để builder tự quyết
Kích thước điểm ảnh chi tiết, hình icon (kiểu Fluent, một nguồn vẽ), chữ trên từng trang theo
giọng ở §5.2, cách dọn file còn khoá sau khi gỡ (§5.5 bước 4) miễn không để lại registry và
không để Office nạp DLL cũ.

## 7. Những điều tôi (Claude) tự quyết, cần người dùng xem lại
1. Theo chế độ sáng/tối của Windows (WinDock chỉ có tối).
2. Tắt tổng có hiệu lực ngay (dừng host, trả cửa sổ); bật và đổi từng app chỉ có hiệu lực khi mở
   lại Office.
3. Không có nút "Tắt ngay" riêng — công tắc tổng làm việc đó.
4. Cập nhật không bắt đóng Office (đổi tên file đang khoá).
5. Chỉ tiếng Việt ở bản này.
6. Cửa sổ cỡ cố định, không có thanh điều hướng bên trái (chỉ hai trang, không cần).
