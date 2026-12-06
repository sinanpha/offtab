# OffTab — tab kiểu Chrome cho Word / Excel / PowerPoint

Thiết kế, 2026-12-06. Viết sau khi spike đã chạy và phủ nhận hướng ban đầu.

---

## 1. Ý định và lý do

Mở nhiều file Office hiện ra nhiều cửa sổ rời, mỗi file một mục trên taskbar.
Mong muốn: chúng nằm chung một chỗ, có thanh tab như Chrome, và đó là hành vi
**mặc định** — mở file ra là đã có tab, không phải bật gì thêm.

Phần "tại sao" người dùng nói rõ nhất không phải tính năng mà là **chi phí
thường trú**: câu hỏi "có chạy nền không" được đặt ba lần. Nên đây không phải
mong muốn phụ, nó là ràng buộc cứng (mục 4).

Phần còn lại của động cơ — đỡ rối taskbar, chuyển file nhanh hơn — là suy đoán
của tôi từ bối cảnh, người dùng chưa nói thành lời. Nếu sai thì phần ưu tiên
tính năng ở mục 8 cần xem lại, chứ kiến trúc thì không đổi.

Toàn bộ viết bằng Rust, theo yêu cầu.

---

## 2. Mục tiêu

- Word, Excel, PowerPoint: các tài liệu đang mở hiện thành tab, nhìn và dùng
  như tab Chrome.
- **Mỗi ứng dụng một thanh tab riêng**: tab Word nằm với tab Word, Excel với
  Excel, PowerPoint với PowerPoint. Không gộp ba ứng dụng vào chung một thanh.
- Mặc định: cài xong, mở file là có tab, không thao tác thêm.
- Không có gì chạy khi không mở Office.
- Mọi tính năng của Office phải nguyên vẹn: ribbon, bàn phím, **mọi hộp thoại**,
  Save As, Print, Protected View, AutoRecover.
- Gỡ cài đặt sạch: không để lại cửa sổ Office nào mất thanh tiêu đề.

## 3. Không làm (non-goals)

- Kéo một tab **rớt ra ngoài** để tạo nhóm tab mới (phiên bản 1 không có).
  Lưu ý: *tách một cửa sổ ra khỏi nhóm* thì **có** — xem mục 8.2 — chỉ không
  làm bằng thao tác kéo thả, và cửa sổ tách ra là cửa sổ Office thường chứ
  không phải nhóm tab mới.
- Kéo đổi thứ tự tab (để phiên bản 2).
- Office bản Mac, Office web, Office cũ hơn 2016.
- Outlook, OneNote, Access, Visio.
- Tài liệu mở trong Protected View (chạy process sandbox riêng — loại trừ,
  xem mục 9).

## 4. Ràng buộc

**Cứng, từ người dùng:**

- Viết bằng Rust. Không C++, không .NET.
- Đóng hết Office → **0 byte RAM**, không process, không dịch vụ, không
  autostart, không tray icon thường trú.

**Cứng, từ spike** (mục 5 — đây là phần quan trọng nhất của tài liệu này):

- **Không được `SetParent`** cửa sổ tài liệu Office.
- **Không được đổi owner** (`GWLP_HWNDPARENT`) của cửa sổ tài liệu Office.
- **Không được `AttachThreadInput`** giữa thread của host và thread của Office.

Vi phạm bất kỳ điều nào trong ba điều trên là Word ngừng mở được hộp thoại modal.

**Môi trường đích — đã kiểm trên máy đích ngày 2026-12-06, không phải giả định:**

| | |
|---|---|
| Windows | 11 Home Single Language 26300 |
| Office | 16.0.20625.20142, Home 2024 Retail, **Click-to-Run** (không phải bản Microsoft Store) |
| Bitness | **x64** (cả Office lẫn `WINWORD.EXE`) |
| Chính sách add-in COM | không có khoá Policies nào chặn; Word đã có sẵn 4 add-in COM đăng ký bình thường |
| Màn hình | 2880×1800, DPI 200%, per-monitor v2 bắt buộc |

Nhưng phần mềm này **sẽ phát cho vài người trong công ty**, nên máy đích không
chỉ có máy này. Hệ quả:

- **Phải build cả x86 lẫn x64.** `cdylib` của add-in bắt buộc trùng bitness với
  Office; nhiều máy văn phòng vẫn cài Office 32-bit. Hai target, hai đường đăng
  ký (`HKCU\...\Addins` nhìn thấy khác nhau giữa tiến trình 32 và 64 bit).
- **Phải dò cấu hình lúc cài và từ chối sạch nếu không hỗ trợ**, thay vì cài
  nửa vời: bản Microsoft Store của Office (ảo hoá registry, chặn add-in
  in-process), Office cũ hơn 16, và chính sách Trust Center / Group Policy chặn
  add-in COM. Trình cài hiện thông báo nói rõ lý do rồi dừng.
- Cơ chế đăng ký HKCU + `LoadBehavior=3` ở mục 7.1 đã xác nhận chạy trên máy
  tác giả; với máy khác thì trình cài phải tự kiểm lại.

Crate `windows` 0.62, Rust edition 2021 — khớp với `windock` và `MacDock` sẵn
có của người dùng để tái dùng được code vẽ.

---

## 5. Các hướng đã cân nhắc

Ba hướng được xét. Hướng được chọn không phải hướng tôi khuyến nghị lúc đầu —
spike đã đổi kết luận.

### A. Nhét cửa sổ Office vào một khung (`SetParent`) — **loại bỏ**

Dựng một cửa sổ frame, bỏ caption cửa sổ tài liệu, chuyển nó thành `WS_CHILD`
rồi `SetParent` vào frame. Đây là cách Office Tab của ExtendOffice làm, và là
cách duy nhất cho ra tab thật sự liền khối.

Hai biến thể: **A1** làm trong process bằng DLL add-in (ưu điểm lớn: 0 process
nền, vì thanh tab nằm luôn trong `WINWORD.EXE`; và vì tab tách theo từng ứng
dụng — đúng thứ người dùng muốn — nên đây không còn là nhược điểm của nó nữa),
**A2** làm từ exe ngoài.

Nói thẳng: sau khi chốt tab tách theo ứng dụng, A1 lẽ ra là hướng tốt nhất —
0 process nền, hình dạng đúng. Nó bị loại **chỉ vì** lỗi hộp thoại, không vì
lý do nào khác.

**Spike phủ nhận cả hai.** Chi tiết ở mục 6. Tóm tắt: khi cửa sổ tài liệu thành
cửa sổ con, Word **không mở được hộp thoại modal nào** — không báo lỗi, nó hoãn
lại; trả cửa sổ về top-level thì hộp thoại bung ra hàng loạt. Word dùng hộp
thoại modal khắp nơi (Save As, Open, Find & Replace, Print, Options, Insert
Table), nên đây là án tử.

A1 còn một đường sống lý thuyết: chạy in-process thì có thể hook `WH_CBT` để
đổi owner cho từng hộp thoại ngay lúc nó sinh ra. Office Tab hẳn làm cách đó.
Nhưng đó là hook vào nội bộ Word, vỡ theo mỗi bản cập nhật Office, và spike
không có bằng chứng nào cho thấy nó chạy. Đổi một rủi ro đã đo được lấy một hy
vọng chưa đo được: không nhận.

### B. Thanh chuyển file đơn thuần — **loại bỏ**

Không đụng cửa sổ Office, chỉ liệt kê các file đang mở trong một thanh nổi,
click thì `SetForegroundWindow`. Bền tuyệt đối.

Loại vì không đạt mục tiêu: nó là cái launcher, không phải tab. Các cửa sổ vẫn
rời rạc, vẫn mỗi cái một kích thước một vị trí. Và nó cũng cần đúng một process
nền như hướng C, nên không rẻ hơn.

### C. Thanh tab dán trên cửa sổ Office — **chọn**

Không `SetParent`, không đổi owner, không `AttachThreadInput`. Chỉ:

- bỏ caption và viền của cửa sổ tài liệu (spike chứng minh việc này **vô hại**),
- đặt nó khít ngay dưới một thanh tab mỏng do mình vẽ,
- ẩn các cửa sổ không phải tab đang chọn.

Cửa sổ Office vẫn là cửa sổ top-level bình thường, nên Office chạy đúng như
Office — hộp thoại, phím tắt, mọi thứ.

Đánh đổi: không kéo tab ra được, lúc chuyển tab có thể nháy nhẹ, và phần dán
(giữ thanh tab bám theo cửa sổ qua Snap/maximize/đổi màn hình) là việc nhiều
công. Nhưng đó là việc **nhiều công mà có đường đi**, khác hẳn lỗi hộp thoại
của hướng A vốn không có đường đi.

---

## 6. Spike đã đo được gì

Spike là một exe Rust bỏ đi (`D:\Code\offtab-spike`, ~380 dòng), chạy trên Word
16 thật với tài liệu bỏ đi. Bốn cấu hình, mỗi cấu hình thử ribbon, gõ chữ, và
hộp thoại (Ctrl+H = Find and Replace, F12 = Save As):

| Cách làm | Ribbon + gõ chữ | Hộp thoại modal |
|---|---|---|
| `SetParent` → `WS_CHILD` | chạy tốt | **chết** |
| Đổi owner, giữ top-level | chạy | **chết** |
| Chỉ bỏ caption + đặt vị trí, **có** `AttachThreadInput` | chạy | **chết** |
| Chỉ bỏ caption + đặt vị trí, **không** `AttachThreadInput` | chạy | **sống** |

Hai thủ phạm độc lập nhau: `SetParent`/đổi owner là một, `AttachThreadInput` là
hai. Bỏ caption — thứ tôi lo nhất — hoàn toàn vô hại.

Cách hộp thoại "chết" đáng ghi lại vì nó đánh lừa người kiểm thử: bấm Ctrl+H
hay F12 trong lúc cửa sổ bị adopt thì **không có gì xuất hiện, cũng không có
lỗi**; liệt kê cả cửa sổ ẩn cũng không thấy. Ngay khi trả cửa sổ về top-level,
"Find and Replace" và "Save As" bung ra cùng lúc. Ai test hời hợt sẽ kết luận
nhầm là chạy được.

Chi tiết kỹ thuật thu được, dùng trực tiếp cho phần hiện thực:

- Class cửa sổ tài liệu: Word `OpusApp`, Excel `XLMAIN`, PowerPoint
  `PPTFrameClass`.
- Hộp thoại riêng của Office: class `bosa_sdm_msword`. Hộp thoại file hệ thống:
  class `#32770`. Lọc nhầm lớp là lý do một lượt đo ban đầu cho kết quả sai.
- Word còn tự sinh thêm cửa sổ `OpusApp` cho bản AutoRecovered và cho cửa sổ ẩn
  nội bộ — phải lọc, không được quản lý mù quáng mọi `OpusApp`.
- Trong vùng client Word vẫn có dải tiêu đề riêng của nó (AutoSave / tên file /
  tài khoản). Bỏ caption của OS không bỏ được dải này.
- Khôi phục style và vị trí cũ chạy sạch qua hàng chục lượt.

---

## 7. Kiến trúc

Hai thành phần, cả hai bằng Rust.

```
   WINWORD.EXE            EXCEL.EXE           POWERPNT.EXE
  ┌───────────┐          ┌───────────┐       ┌───────────┐
  │ offtab    │          │ offtab    │       │ offtab    │   DLL add-in
  │ _addin.dll│          │ _addin.dll│       │ _addin.dll│   (COM in-proc)
  └─────┬─────┘          └─────┬─────┘       └─────┬─────┘
        │   named pipe \\.\pipe\offtab             │
        └────────────────┬─────────────────────────┘
                         ▼
                ┌──────────────────┐
                │   offtab.exe     │   vẽ thanh tab (Direct2D)
                │   (host)         │   quản lý vị trí cửa sổ
                └──────────────────┘   thoát khi app Office cuối đóng
```

### 7.1 `offtab-addin` — DLL add-in

Crate `cdylib`. COM in-process server, cài đặt `IDTExtensibility2`, đăng ký cho
cả ba app dưới `HKCU\Software\Microsoft\Office\{Word,Excel,PowerPoint}\Addins\
OffTab.Connect` với `LoadBehavior=3`. Chỉ ghi HKCU — không cần quyền admin,
không cần `regsvr32`.

Nhiệm vụ:

- `OnConnection`: giành named mutex `Local\OffTab.Host`; ai giành được thì
  `CreateProcess` host. Sau đó nối vào named pipe.
- Bắt event vòng đời tài liệu của app mình (Word: `DocumentOpen`, `NewDocument`,
  `DocumentBeforeClose`, `WindowActivate`; Excel và PowerPoint: các event tương
  đương), gửi cho host: mở / đóng / đổi tên / kích hoạt, kèm `HWND`, tiêu đề,
  đường dẫn, loại app.
- `OnBeginShutdown` / `OnDisconnection`: báo host rồi ngắt.
- Canh chừng host: nếu pipe đứt bất thường, **tự khôi phục caption** cho các cửa
  sổ của app mình. Đây là lưới an toàn, xem mục 10.

Vì sao phải có add-in thay vì để host tự dò cửa sổ: host chỉ thấy `HWND` và
tiêu đề, không biết đường dẫn file, không phân biệt được cửa sổ AutoRecovered
với cửa sổ thật, và quan trọng nhất là không biết **khi nào Office khởi động**
để tự bật lên. Add-in giải quyết cả ba.

**Nguồn `HWND` — đã xác minh, không phải giả định.** Điểm này đáng lo vì Word
đời cũ không có cách lấy handle qua object model, và nếu phải dò theo tiêu đề
thì toàn bộ lập luận "không phụ thuộc class name" sụp. Đã thử trực tiếp trên
Word 16 của máy đích:

- `Word.Application.Windows(i).Hwnd` **có tồn tại** và trả về đúng `HWND` của
  cửa sổ `OpusApp` **top-level** (`GetParent` = 0, `GetAncestor(GA_ROOT)` = chính nó).
- Excel (`Window.Hwnd`) và PowerPoint (`DocumentWindow.HWND`) vốn đã có sẵn
  trong object model.

Nên add-in lấy `HWND` thẳng từ object model, không bao giờ phải khớp theo tiêu
đề. Tiêu đề chỉ dùng để **hiển thị** trên tab.

### 7.2 `offtab-host` — tiến trình vẽ thanh tab

Crate `bin`. Một process, nhưng **tối đa ba cửa sổ thanh tab — mỗi ứng dụng
một cái**, tạo theo nhu cầu: chỉ mở Word thì chỉ có một thanh. Mỗi thanh là một
cửa sổ ứng dụng thật (có mục trên taskbar — lý do ở đoạn "thanh tiêu đề thay
thế" bên dưới), không caption, topmost so với cửa sổ Office nó đang dẫn. Vẽ
bằng Direct2D theo đúng khuôn mẫu `windock` đã có.

Một process phục vụ cả ba vì vòng đời đơn giản hơn hẳn (một mutex, một pipe,
một chỗ đếm để biết khi nào thoát) và vẫn giữ được ràng buộc 0 byte khi đóng
Office. Ba thanh tab là ba cửa sổ, không phải ba process.

Trạng thái: mỗi app một nhóm tab độc lập
`(hwnd, tiêu đề, đường dẫn, style gốc, rect gốc)`, cộng chỉ số tab đang chọn
và **hình học của nhóm** (màn hình, vị trí, kích thước, có đang maximize không).
Nhóm rỗng thì huỷ cửa sổ thanh tab của app ấy.

Hình học của nhóm được ghi vào file trạng thái (mục 10) và dùng lại ở lần mở
sau, theo từng app. Lần đầu tiên chưa có gì để nhớ thì nhóm mở trên màn hình
chứa tài liệu đầu tiên, kích thước bằng cửa sổ Office gốc.

**Một tab là một cửa sổ, không phải một tài liệu.** Word (Window > New Window),
Excel và PowerPoint đều cho một tài liệu có nhiều cửa sổ top-level. Vì thứ mình
quản lý là cửa sổ nên khoá chính là `HWND`; hai tab trỏ cùng một đường dẫn là
hợp lệ và phải hiển thị được (thêm hậu tố `:2` như chính Office làm).

Khi nhận "tài liệu mới mở":

1. Lưu `GWL_STYLE`, `GWL_EXSTYLE`, `GetWindowRect` gốc.
2. Bỏ `WS_CAPTION | WS_THICKFRAME | WS_MINIMIZEBOX | WS_MAXIMIZEBOX`, bỏ
   `WS_EX_APPWINDOW | WS_EX_WINDOWEDGE | WS_EX_CLIENTEDGE`.
   **Giữ nguyên `WS_POPUP`, `WS_SYSMENU`, parent, owner.**
3. `SetWindowPos` vào ngay dưới thanh tab, `SWP_FRAMECHANGED`.
4. Ẩn khỏi taskbar bằng `ITaskbarList::DeleteTab`.
5. Thêm tab, cho nó thành tab đang chọn.

Chuyển tab: `ShowWindow(SW_HIDE)` cửa sổ cũ, `ShowWindow(SW_SHOW)` +
`SetForegroundWindow` cửa sổ mới. Không `SetFocus` xuyên process, không
`AttachThreadInput`.

**Thanh tab đóng vai trò thanh tiêu đề thay thế.** Đây là phần việc lớn nhất
của dự án và là quyết định của tôi, không phải người dùng chốt. Sau khi bỏ
`WS_CAPTION`, cửa sổ Office không còn thanh tiêu đề, không còn nút thu nhỏ /
phóng to / đóng, không còn viền kéo, và `ITaskbarList::DeleteTab` lấy nốt mục
trên taskbar. Nếu không bù lại thì người dùng thu nhỏ xong là **không có đường
quay lại** — hỏng trong năm phút đầu dùng thử. Vậy cửa sổ thanh tab phải tự
dựng lại toàn bộ phần đó:

- Ba nút thu nhỏ / phóng to / đóng ở góc phải thanh tab.
- Kéo vùng trống của thanh tab = di chuyển cả nhóm. Nháy đúp = phóng to / khôi phục.
- Trả `HTLEFT`/`HTRIGHT`/`HTBOTTOM`… trong `WM_NCHITTEST` ở mép để kéo đổi kích thước.
- Tham gia Aero Snap, Win+Mũi tên, Snap Layouts (đến từ `WM_NCHITTEST` trả
  `HTCAPTION`/`HTMAXBUTTON` đúng chỗ).
- Alt+Space mở system menu.

**Hệ quả: cửa sổ thanh tab không được là `WS_EX_TOOLWINDOW`.** Nó phải là cửa
sổ ứng dụng thật, có nút trên taskbar, có icon theo app (Word xanh, Excel
xanh lá, PowerPoint cam) — vì nó chính là mục taskbar duy nhất đại diện cho cả
nhóm tab của app đó.

**Thanh tab là chủ hình học, cửa sổ Office đi theo.** Chỉ một bên được làm chủ,
và phải là thanh tab: người dùng kéo/snap/resize thanh tab, host tính rect mới
rồi `SetWindowPos` cửa sổ Office xuống ngay dưới, đồng bộ trong cùng một lượt
xử lý message. Nếu làm ngược lại — để Office làm chủ rồi bar chạy theo qua
`WinEventHook` out-of-context — thì hook là bất đồng bộ, thanh tab sẽ trễ và
giật thấy rõ trong lúc kéo và trong animation của Snap. Hướng này cũng xoá luôn
tình huống "người dùng tự kéo cửa sổ Office ra", vì sau khi bỏ caption và viền
thì họ không kéo được nữa.

`WinEventHook` vẫn cần, nhưng chỉ để **đối chiếu**, không phải để dẫn:
`EVENT_SYSTEM_FOREGROUND` (ẩn/hiện thanh tab), `EVENT_SYSTEM_MINIMIZESTART/END`,
và `EVENT_OBJECT_LOCATIONCHANGE` lọc theo `OBJID_WINDOW` để bắt những lần
Office tự đổi vị trí ngoài ý mình. Khi cửa sổ Office không còn là cửa sổ trước
thì **ẩn thanh tab** (nếu không nó sẽ nổi đè lên app khác); hộp thoại do chính
Office mở vẫn tính là "của mình" nên không ẩn.

Thoát: đếm số process Office đang nối. Về 0 thì `PostQuitMessage`. Thêm chốt
thứ hai: giữ `HANDLE` từng process Office, `WaitForSingleObject` trên thread
riêng — Office crash không kịp báo thì host vẫn biết và thoát.

### 7.3 IPC

Named pipe `\\.\pipe\offtab`, message có tiền tố độ dài, nội dung JSON
(`serde_json`) để còn debug được bằng mắt. Thông lượng thấp (vài message mỗi
lần mở/đóng file) nên không cần tối ưu.

---

## 8. Hành vi người dùng thấy

Mở Word và Excel cùng lúc thì có hai cửa sổ, mỗi cửa sổ một thanh tab riêng:

```
┌──────────────────────────────────────────────┐
│ Báo cáo.docx ×│ Hợp đồng.docx ×│ Phụ lục × │+│  ← thanh tab của Word
├══════════════════════════════════════════════┤
│  File  Home  Insert  Design  Layout  …       │  ← Word thật, đã bỏ caption
│                                              │

┌──────────────────────────────────────────────┐
│ DoanhThu.xlsx ×│ KPI.xlsx ×│                +│  ← thanh tab của Excel
├══════════════════════════════════════════════┤
│  File  Home  Insert  Page Layout  …          │  ← Excel thật
│                                              │
```

- **Mỗi ứng dụng một thanh tab riêng** — người dùng chốt. Thanh tab của Word
  chỉ chứa tài liệu Word; Excel và PowerPoint tương tự. Ba thanh độc lập nhau
  về tab đang chọn, vị trí và kích thước. Đây cũng là hình dạng Office Tab dùng
  nhiều năm nay, nên khớp với thứ người dùng quen.
- Click tab = chuyển. Chuột giữa = đóng. Nút `+` = tạo tài liệu mới cùng loại
  với tab đang chọn.
- **Phiên bản 1 không chiếm phím tắt nào.** Chuyển tab bằng chuột. Đây là
  quyết định của tôi: Ctrl+Tab đã có nghĩa sẵn trong Office — trong Word nó
  chèn ký tự tab khi con trỏ ở trong bảng, trong Excel nó vốn đã chuyển
  workbook — nên chiếm nó là vi phạm trực tiếp mục tiêu "mọi tính năng của
  Office phải nguyên vẹn". Bắt được nó mà không `AttachThreadInput` thì phải
  đặt `WH_KEYBOARD_LL`, tức là một điểm nối tiếp trên toàn bộ input của máy,
  nặng hơn nhiều so với giá trị nó mang lại. Nếu dùng thật thấy thiếu, phiên
  bản 2 thêm một tổ hợp **không** trùng Office (ví dụ Ctrl+Alt+PgUp/PgDn) và
  chỉ chuyển tiếp khi một cửa sổ đang quản lý là cửa sổ trước.
- Đóng tab đi qua đường đóng của chính Office, nên hộp thoại "Lưu thay đổi?"
  hiện ra bình thường.
- Thu nhỏ / phóng to / Snap thanh tab thì cửa sổ tài liệu đi theo.

Thứ tự ưu tiên nếu phải cắt: chuyển tab, đóng tab, và các nút thu nhỏ / phóng
to / đóng của nhóm là cốt lõi; nút `+` là phần thêm.

### 8.1 Tách một cửa sổ ra khỏi nhóm

Người dùng chốt là cần, vì gom hết vào tab thì mất hẳn cách làm việc hai file
cạnh nhau: Word có View Side by Side, Excel hay mở mỗi màn hình một workbook,
và kéo nội dung giữa hai tài liệu là việc thường ngày.

- Chuột phải vào tab > **Tách ra**. Cửa sổ đó được khôi phục `WS_CAPTION`,
  `WS_THICKFRAME`, `WS_SYSMENU`, các nút thu nhỏ/phóng to, trả lại mục trên
  taskbar (`ITaskbarList::AddTab`), và host thôi quản lý nó. Nó trở lại là cửa
  sổ Word bình thường, kéo đi đâu cũng được.
- Cửa sổ đã tách vẫn nằm trong danh sách của host nhưng ở trạng thái
  `Detached`, hiện mờ ở cuối thanh tab để còn **Nhập lại** được.
- Tách tab cuối cùng của một app thì cửa sổ thanh tab của app đó biến mất.
- Trạng thái tách/nhập được nhớ theo đường dẫn file trong file trạng thái, nên
  file nào bạn hay tách ra thì lần sau mở cũng tách sẵn.

Hệ quả lên cấu trúc: cửa sổ phải **rời và nhập lại được giữa chừng**, nên phần
lưu/khôi phục style và rect phải làm được theo từng cửa sổ, bất cứ lúc nào —
không phải chỉ lúc host thoát. Đây là lý do nó nằm trong phiên bản 1 chứ không
thêm sau: thêm sau là phải sửa lại mô hình trạng thái.

### 8.2 Hạn chế đã biết, không khắc phục được trong hướng C

**Dải tiêu đề riêng của Word vẫn còn.** Bỏ caption của hệ điều hành không bỏ
được dải AutoSave / tên file / tài khoản mà Word tự vẽ trong vùng client của
nó (mục 6 đã đo). Kết quả là thanh tab của mình nằm trên dải đó, trên ribbon —
ba tầng, không phẳng như Chrome.

Tôi đã cân nhắc hai cách gỡ và loại cả hai: đẩy cửa sổ Office lệch lên để dải
đó bị cắt khỏi màn hình thì phá vỡ việc dán, việc canh giữa hộp thoại và Snap;
còn chặn nó từ bên trong process là đúng loại hook nội bộ Office mà mục 5 đã
loại bỏ khi gạt A1.

Nói thẳng cái giá: **hướng C cho ra "có tab", không cho ra "giống hệt Chrome".**

Người dùng đã xem ảnh chụp từ spike (`docs/anh/spike-word-trong-khung.png`) và
**chấp nhận** đánh đổi này. Không cần spike A1 nữa. Nếu sau này đổi ý thì
đường quay lại là một spike riêng cho `WH_CBT` in-process, không phải sửa dần
hướng C.

---

## 9. Trường hợp biên

| Tình huống | Cách xử lý |
|---|---|
| Protected View | Chạy process sandbox riêng, không quản lý. Để nó là cửa sổ thường. Khi người dùng bấm "Enable Editing", Office mở lại trong process chính → lúc đó mới nhận vào tab. |
| PowerPoint trình chiếu | Tạm bỏ quản lý, ẩn thanh tab, trả lại khi thoát trình chiếu. |
| Cửa sổ AutoRecovered của Word | Là `OpusApp` thật, có tài liệu thật → nhận vào tab như bình thường. Phân biệt bằng dữ liệu từ add-in, không đoán theo tiêu đề. |
| Cửa sổ `OpusApp` ẩn nội bộ của Word | Bỏ qua: add-in chỉ báo cửa sổ gắn với một `Document` thật. |
| Excel có cửa sổ chính ẩn | Tương tự: chỉ quản lý cửa sổ gắn với `Workbook`. |
| Hộp thoại modal của Office | Không đụng vào. Chúng là cửa sổ top-level owned bởi cửa sổ tài liệu, vốn vẫn top-level, nên chạy đúng. |
| Đổi màn hình / đổi DPI | Host là per-monitor aware v2; tính lại vị trí trong `EVENT_OBJECT_LOCATIONCHANGE`. |
| Một tài liệu mở nhiều cửa sổ (Window > New Window) | Hợp lệ: mỗi cửa sổ một tab, thêm hậu tố `:2` như Office làm. Khoá là `HWND`, không phải đường dẫn. |
| Người dùng kéo cửa sổ Office | Không kéo được nữa (đã bỏ caption và viền). Di chuyển nhóm bằng cách kéo thanh tab. |
| Office cập nhật | Không phụ thuộc class name để vận hành (chỉ dùng lúc dò ban đầu); `HWND` đến từ add-in. |

---

## 10. An toàn — phần không được phép sai

Anti-goal nặng nhất: **mất dữ liệu của người dùng**. Trong spike đã có một lần
suýt chạm vào tài liệu thật đang mở, phải dừng lại hỏi. Hướng C an toàn hơn
hướng A đúng ở điểm này, và phải giữ được ưu thế đó:

- Cửa sổ Office **không bao giờ** là con của cửa sổ do mình tạo. Host chết thì
  cửa sổ tài liệu không hề hấn, chỉ mất thanh tiêu đề.
- Lưới an toàn ba lớp khi host chết bất thường:
  1. Add-in thấy pipe đứt → khôi phục style cho cửa sổ của app mình.
  2. Host ghi style gốc ra một file trạng thái; lần chạy sau đọc lại và khôi
     phục cho cửa sổ còn sót.
  3. Một lệnh `offtab.exe --restore-all` khôi phục mọi cửa sổ Office về mặc
     định, dùng khi mọi thứ khác hỏng.
- Không bao giờ gửi `WM_DESTROY`, `TerminateProcess`, hay bất cứ gì cưỡng bức
  tới cửa sổ Office. Đóng tab chỉ gửi `WM_CLOSE`.
- Gỡ cài đặt: xoá khoá HKCU và khôi phục mọi cửa sổ trước khi xoá file.

**Kiểm thử chạy trên chính máy làm việc của tác giả** — người dùng đã đồng ý,
kèm lưới an toàn. Ba quy tắc bắt buộc, không được bỏ qua lần nào:

1. `--restore-all` phải tồn tại và chạy được **trước** lần chạy thử đầu tiên
   (mục 12, mốc 0).
2. Chỉ dùng tài liệu bỏ đi. Không bao giờ để host quản lý một cửa sổ đang mở
   tài liệu thật; lọc theo đường dẫn trong lúc phát triển.
3. Hỏi người dùng trước mỗi lần cần đóng Word hoặc cần Word không có tài liệu
   nào đang mở. Trong spike đã có một lần suýt chạm tài liệu thật, phải dừng
   lại hỏi — giữ đúng phản xạ đó.

---

## 11. Để lại cho người hiện thực

- Chi tiết vẽ thanh tab bằng Direct2D (màu, bo góc, animation): theo khuôn mẫu
  `windock`, không quy định ở đây.
- Định dạng message cụ thể trên pipe.
- Cách cài event sink IDispatch cho từng app (Word/Excel/PowerPoint khác nhau
  về tên event).
- Có làm đa ngôn ngữ cho giao diện hay không (hiện chỉ cần tiếng Việt).
- Chi tiết bên trong trình cài đặt, miễn đạt yêu cầu ở mục 12 mốc 6.

**Không để lại cho người hiện thực, đây là quyết định của tôi:** phiên bản 1
**không ký số Authenticode**. Phát cho vài người trong cùng công ty thì chi phí
mua chứng chỉ chưa đáng, đổi lại người cài sẽ gặp cảnh báo SmartScreen ở
`offtab.exe` và có thể gặp cảnh báo Trust Center ở DLL add-in — trình cài phải
nói trước điều này bằng tiếng Việt, kèm hướng dẫn bấm qua. Nếu sau này phát
rộng hơn thì mua chứng chỉ là việc đầu tiên phải làm.

---

## 12. Thứ tự dựng đề nghị

0. **`offtab.exe --restore-all` trước tiên.** Chỉ cần nó quét mọi cửa sổ
   `OpusApp` / `XLMAIN` / `PPTFrameClass` và trả `WS_CAPTION | WS_THICKFRAME |
   WS_SYSMENU | WS_MINIMIZEBOX | WS_MAXIMIZEBOX` về. Mục 10 xếp việc này ở mốc
   4, nhưng như thế là sai thứ tự: từ mốc 1 trở đi mọi lần chạy thử đều có thể
   để lại cửa sổ Word cụt đầu, nên cái nút thoát hiểm phải có **trước** lần
   chạy thử đầu tiên. Khoảng 80 dòng.
1. Host đơn độc: thanh tab + quản lý cửa sổ, tự dò `OpusApp` bằng `EnumWindows`
   (tạm, để chạy được sớm). Chứng minh phần dán và chuyển tab trên Word.
2. Phần thanh tiêu đề thay thế (mục 7.2): nút thu nhỏ/phóng to/đóng, kéo di
   chuyển, kéo đổi kích thước, Snap, mục taskbar. Tách riêng vì đây là khối
   việc lớn nhất và độc lập với Office.
3. Thêm Excel và PowerPoint: cùng cơ chế, nhưng mỗi app một cửa sổ thanh tab
   riêng do cùng một host quản lý.
4. DLL add-in + pipe, thay phần tự dò bằng dữ liệu thật; bật/tắt host theo vòng
   đời Office.
5. Phần còn lại của lưới an toàn (file trạng thái, add-in tự khôi phục khi pipe đứt).
6. Trình cài đặt và gỡ cài đặt, cho cả hai bitness. Trình cài phải: dò bitness
   Office và chọn đúng DLL; từ chối sạch nếu gặp bản Microsoft Store, Office cũ
   hơn 16, hoặc chính sách chặn add-in COM; báo trước về cảnh báo SmartScreen;
   và khi gỡ thì khôi phục mọi cửa sổ rồi mới xoá file.

Mốc 1 là mốc đáng chạy thử tay sớm nhất: nếu phần dán khó chịu khi dùng thật
thì biết ngay, trước khi bỏ công vào COM.

**Mỗi mốc phải qua cùng một bảng kiểm, làm tay, trên Office thật.** Mục 6 đã
chứng minh kiểm hời hợt cho kết quả dương tính giả — hộp thoại không báo lỗi,
nó im lặng xếp hàng. Bảng kiểm tối thiểu, chạy trên tài liệu bỏ đi: Ctrl+H ra
hộp thoại Find and Replace và dùng được; F12 ra Save As và lưu được thật; Ctrl+P
ra Backstage; Insert > Table > Insert Table ra hộp thoại; gõ tiếng Việt có dấu;
đóng tab khi tài liệu chưa lưu thì hiện hỏi "Lưu thay đổi?"; và `--restore-all`
trả mọi cửa sổ về bình thường. Bảng kiểm này là một hạng mục bàn giao, không
phải việc làm thêm lúc rảnh.
