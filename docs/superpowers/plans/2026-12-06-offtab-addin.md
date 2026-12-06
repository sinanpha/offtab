# OffTab — Add-in & IPC (Kế hoạch 2, mốc 4–5) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Dựng giao thức named pipe (`\\.\pipe\offtab`), server IPC + mutex đơn bản + watchdog vòng đời Office trong `offtab-host`, và COM add-in DLL (`offtab-addin.dll`, `cdylib`, hai bitness x64 & x86) để `offtab.exe` tự bật theo Office, lấy `HWND` + đường dẫn thật từ object model, tự khôi phục khi host chết và tự thoát về 0 byte RAM khi đóng hết Office.

**Architecture:** `offtab-core::ipc` định nghĩa bản tin JSON tiền tố độ dài 4 byte (thuần Rust, không Win32). `offtab-host` giữ named mutex `Local\OffTab.Host`, mở named pipe server đa client, theo dõi PID từng tiến trình Office bằng `WaitForSingleObject`, và thoát sạch khi tất cả Office đóng. `offtab-addin` là `cdylib` COM in-proc cài `IClassFactory` + `IDTExtensibility2` (ProgID `OffTab.Connect`, đăng ký HKCU `LoadBehavior=3`, không cần quyền admin), gọi `offtab.exe --from-addin`, gửi `HWND`/tiêu đề/đường dẫn thật qua pipe, và có luồng canh pipe để tự khôi phục style nếu host chết bất thường (Lưới an toàn lớp 1, thiết kế §10).

**Tech Stack:** Rust edition 2021, `windows` 0.62, `serde` + `serde_json`, `cdylib` build cho cả `x86_64-pc-windows-msvc` và `i686-pc-windows-msvc`.

**Spec:** [`docs/design/2026-12-06-offtab-design.md`](../../design/2026-12-06-offtab-design.md) (§7.1, §7.2, §7.3, §10)

## Global Constraints

- Rust thuần (edition 2021), `windows` 0.62. Không C++, không .NET.
- Đóng hết Office → **0 byte RAM**, không process, không dịch vụ, không autostart, không tray icon thường trú.
- **Không bao giờ** `SetParent`, đổi owner (`GWLP_HWNDPARENT`), hay `AttachThreadInput` cửa sổ tài liệu Office.
- `offtab-core` không phụ thuộc crate `windows` (R5).
- Cả `x86_64-pc-windows-msvc` lẫn `i686-pc-windows-msvc` phải build `--release` xanh không cảnh báo.
- CLSID cố định cho `OffTab.Connect`: `{7E4C9A10-3B2F-4D88-9A41-6F8E2C1B4D01}`.

## Review Focus

1. **Độ dài khung IPC hỏng hoặc quá lớn** (0 byte hoặc > 1 MiB): `read_frame` phải từ chối trước khi cấp phát bộ nhớ. → Task 1.
2. **Hai tiến trình Office khởi động cùng lúc** (Word + Excel mở song song): `Local\OffTab.Host` đảm bảo chỉ một `offtab.exe` chạy. → Task 2.
3. **Office crash không kịp gửi `Bye`**: thread `OpenProcess(SYNCHRONIZE)` + `WaitForSingleObject` báo cho host dọn tab và thoát khi hết Office. → Task 2.
4. **Host crash khi đang quản lý cửa sổ Office**: luồng canh pipe trong `offtab-addin.dll` phát hiện đứt pipe và tự khôi phục style cho cửa sổ mất caption trong tiến trình của mình (Lưới an toàn lớp 1). → Task 3.
5. **Tắt Office sạch không treo**: `OnBeginShutdown` / `OnDisconnection` gửi `Bye`, dừng thread canh pipe và giải phóng COM sạch. → Task 3.

---

### Task 1: Giao thức IPC trong `offtab-core::ipc`
- Files: `crates/offtab-core/src/ipc.rs`, `crates/offtab-core/src/lib.rs`
- Produces: `PIPE_NAME`, `HOST_MUTEX_NAME`, `MAX_FRAME_BYTES`, `ClientMsg`, `HostMsg`, `write_frame`, `read_frame` + 5 unit test (TDD RED → GREEN).

### Task 2: Named Pipe Server, Mutex đơn bản và Watchdog PID trong `offtab-host`
- Files: `crates/offtab-host/src/ipc.rs`, `crates/offtab-host/src/app.rs`, `crates/offtab-host/src/main.rs`, `crates/offtab-host/Cargo.toml`
- Produces: `HostMutex`, `IpcServer`, `IpcEvent`, `WM_APP_IPC_WAKE`, `App::handle_ipc_event`, cờ `--from-addin` và `--all`, kèm integration test trên Windows Named Pipe thật.

### Task 3: COM Add-in DLL (`crates/offtab-addin`, `cdylib`)
- Files: `Cargo.toml` (thêm member), `crates/offtab-addin/Cargo.toml`, `crates/offtab-addin/src/lib.rs`, `crates/offtab-addin/src/com.rs`, `crates/offtab-addin/src/office.rs`, `crates/offtab-addin/src/pipe_client.rs`
- Produces: `offtab_addin.dll` (`x86_64` & `i686`) xuất `DllGetClassObject` + `DllCanUnloadNow`, cài `IClassFactory` + `IDTExtensibility2`, tự bật `offtab.exe --from-addin`, gửi `HWND`/tiêu đề/đường dẫn từ Office object model, và tự khôi phục style khi pipe đứt bất thường.

---

### Tiếp theo: Kế hoạch 3 (Mốc 6 — `crates/offtab-setup`)
- Trình cài đặt / gỡ cài đặt `offtab-setup.exe` dò phiên bản & bitness Office (`x64`/`x86`), từ chối sạch Microsoft Store / Office < 16 / chính sách chặn add-in COM, ghi HKCU `CLSID` + `Office\...\Addins\OffTab.Connect` (`LoadBehavior=3`), giải thích cảnh báo SmartScreen/Trust Center, và khi gỡ chạy `--restore-all` trước khi xoá file.
