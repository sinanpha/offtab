# OffTab Setup có giao diện — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Một file `OffTab-Setup.exe` có giao diện Windows 11 (theo WinDock) để cài/cập nhật, bật/tắt
OffTab (tổng và từng app) và gỡ sạch; vẫn giữ chế độ dòng lệnh.

**Architecture:**
- Lõi không có giao diện, có test: `registry.rs` (mở rộng, chạy được trên khoá gốc thử), `machine.rs`
  (đọc trạng thái máy, chọn trang), `install.rs` (cài, cập nhật, gỡ, bật/tắt), `payload.rs` (bytes nhúng).
- Giao diện vẽ tay như WinDock: `ui/` gồm hạ tầng vẽ chép từ WinDock (`gfx`, `text`), `theme` sáng/tối,
  `layout` (hình học thuần), `model` (máy trạng thái thuần: sự kiện → lệnh), `window` (Win32, Mica,
  DPI, luồng phụ chạy lệnh).
- `main.rs` chọn CLI hay giao diện; exe ở subsystem `windows`, CLI gắn console cha.

**Tech Stack:** Rust 2021, `windows` 0.62, `tiny-skia` 0.11 + `windows-numerics` 0.3 (có trong cache cargo
`D:\Dev\Rust\cargo`), DirectWrite/Direct2D, DWM Mica. Test bằng `cargo test -p offtab-setup`.

**Spec:** `docs/superpowers/specs/2026-12-09-offtab-setup-gui-design.md` (đã duyệt 2026-12-09).
Nguồn giao diện mẫu: `D:\Code\windock\src\{gfx.rs,text.rs,theme.rs,settings_frame.rs,settings.rs}`.

## Global Constraints

- Chỉ ghi vào `HKCU`, `%LOCALAPPDATA%\OffTab`, `%APPDATA%\Microsoft\Windows\Start Menu\Programs`. Không bao giờ cần Admin; manifest `asInvoker`.
- Luôn trả cửa sổ Office (`bin\offtab.exe --restore-all`) **trước** khi tắt add-in hay xoá file.
- Không bắt đóng Office để cập nhật hay gỡ: file đang khoá thì đổi tên `<tên>.old-<unix giây>` rồi ghi/xoá.
- Test registry chỉ chạy dưới `HKCU\Software\OffTabTest\<tên test>\…` và tự dọn; không bao giờ đụng khoá thật trong test.
- Test file chỉ chạy trong thư mục tạm riêng của test (`std::env::temp_dir()/offtab-setup-test-<tên>`).
- Chuỗi giao diện tiếng Việt, gom ở `ui/strings.rs`.
- Không timer hoạt ảnh; chỉ vẽ lại khi trạng thái đổi.
- Per-Monitor DPI V2; chữ sắc ở 1.0/1.25/1.5/2.0.
- Thử trên Office thật chỉ với tài liệu sandbox; trước khi giả lập chuột/phím: máy rảnh > 60 s, đúng cửa sổ đích, dừng nếu người dùng thao tác. Hỏi trước khi đóng Office.
- Mỗi task là một commit, kết thúc bằng `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`. Sau `cargo fmt`: `git checkout -- crates/offtab-addin/src/word_events.rs crates/offtab-host/src/trace.rs`.

## Review Focus

1. **Tên file chứa "setup" mà thiếu manifest** → Windows tự bật UAC (installer detection). Exe phải có manifest `asInvoker`; kiểm bằng chạy `dist\OffTab-Setup.exe` không hiện UAC (Task 4, bước kiểm).
2. **Cập nhật khi Word đang mở giữ `offtab_addin.dll`** → không lỗi, không bắt đóng Word; Word đang mở vẫn chạy bản cũ (Task 3: `place_file_renames_a_locked_file`).
3. **Gỡ khi chính `offtab-setup.exe` trong `bin\` đang chạy** (mở từ Start menu rồi bấm Gỡ) → registry và lối tắt vẫn xoá ngay; exe tự xoá sau khi thoát (Task 3: `uninstall_plan_defers_the_running_exe`).
4. **Office đã tự tắt add-in (`LoadBehavior = 2`)** → bảng điều khiển báo đúng, gạt bật lại thì về 3 và mục DisabledItems trỏ tới DLL OffTab bị xoá (Task 1: `disabled_items_blob_matches_the_dll_path`, `load_behavior_2_reads_as_disabled_by_office`).
5. **Bấm liên tục khi đang chạy một việc** (gạt công tắc trong lúc tắt tổng đang chạy `--restore-all`) → bị bỏ qua, không chạy hai việc song song (Task 6: `input_is_ignored_while_working`).

---

### Task 1: Registry — khoá gốc thử, app, LoadBehavior, lựa chọn đã nhớ, DisabledItems

**Files:**
- Modify: `Cargo.toml` (gốc) — thêm `[workspace.package] version = "0.2.0"`; bốn crate dùng `version.workspace = true`.
- Modify: `crates/offtab-setup/src/registry.rs`
- Modify: `crates/offtab-setup/src/main.rs` (chỉ đổi lời gọi `register_hkcu`/`unregister_hkcu` sang `Reg`)

**Interfaces:**
- Produces:
  - `pub enum OfficeApp { Word, Excel, PowerPoint }`, `OfficeApp::ALL: [OfficeApp; 3]`, `fn reg_name(self) -> &'static str` ("Word"/"Excel"/"PowerPoint"), `fn label(self) -> &'static str` (cùng chữ), `fn index(self) -> usize`.
  - `pub type AppChoices = [bool; 3]` (theo `OfficeApp::index`).
  - `pub enum AddinLoad { On, Off, DisabledByOffice, Missing }`; `pub fn addin_load_from(value: Option<u32>) -> AddinLoad` (3→On, 2→DisabledByOffice, 0→Off, None→Missing, khác→Off).
  - `pub fn blob_mentions_path(blob: &[u8], path: &str) -> bool` — `blob` chứa `path` mã UTF-16LE, không phân biệt hoa thường.
  - `pub struct Reg { base: String }`; `Reg::real()` (base rỗng), `Reg::test(name: &str)` (base `Software\OffTabTest\<name>\`), `fn wipe_test_root(&self)` (chỉ khi là khoá thử).
  - Trên `Reg` (mọi đường dẫn = `base` + đường dẫn thật):
    - `fn register(&self, bitness: Bitness, dll: &Path, setup_exe: &Path, load: AppChoices, size_kb: u32) -> Result<(), String>` — như `register_hkcu` hiện nay, nhưng `LoadBehavior` = 3/0 theo `load`, thêm `DisplayIcon = "<setup_exe>",0`, `EstimatedSize = size_kb` (DWORD), `QuietUninstallString = "<setup_exe>" --uninstall --yes`, và `Software\OffTab\Bitness` = "x64"/"x86".
    - `fn unregister(&self)` — như `unregister_hkcu` + xoá `Software\OffTab`.
    - `fn installed_version(&self) -> Option<String>` (DisplayVersion), `fn installed_bitness(&self) -> Option<Bitness>`.
    - `fn addin_load(&self, app: OfficeApp, view: Bitness) -> AddinLoad`, `fn set_addin_load(&self, app: OfficeApp, on: bool, view: Bitness) -> Result<(), String>`.
    - `fn master_enabled(&self) -> bool` (`Software\OffTab\Enabled`, mặc định true), `fn set_master_enabled(&self, on: bool) -> Result<(), String>`.
    - `fn remembered_choices(&self) -> AppChoices` (`Software\OffTab\{Word,Excel,PowerPoint}` DWORD, mặc định true), `fn remember_choices(&self, c: AppChoices) -> Result<(), String>`.
    - `fn clear_disabled_items(&self, app: OfficeApp, dll: &Path) -> usize` — xoá các giá trị REG_BINARY dưới `Software\Microsoft\Office\16.0\<App>\Resiliency\DisabledItems` mà `blob_mentions_path`; trả số đã xoá.
- Bỏ `pub fn register_hkcu`/`unregister_hkcu` (thay bằng `Reg`).

- [ ] **Step 1: Viết test (trong `registry.rs`, `#[cfg(test)] mod tests`)**

```rust
#[test] fn load_behavior_values_map_to_states() {
    assert_eq!(addin_load_from(Some(3)), AddinLoad::On);
    assert_eq!(addin_load_from(Some(0)), AddinLoad::Off);
    assert_eq!(addin_load_from(Some(2)), AddinLoad::DisabledByOffice);
    assert_eq!(addin_load_from(None), AddinLoad::Missing);
    assert_eq!(addin_load_from(Some(9)), AddinLoad::Off);
}
#[test] fn disabled_items_blob_matches_the_dll_path() {
    let path = r"C:\Users\A\AppData\Local\OffTab\bin\offtab_addin.dll";
    let mut blob = vec![1, 0, 0, 0];
    blob.extend(path.to_uppercase().encode_utf16().flat_map(u16::to_le_bytes));
    blob.extend([0, 0]);
    assert!(blob_mentions_path(&blob, path));
    assert!(!blob_mentions_path(&blob, r"C:\Other\x.dll"));
}
#[test] fn register_then_read_back_on_a_test_root() {
    let reg = Reg::test("register_read_back");
    reg.register(Bitness::X64, Path::new(r"C:\t\offtab_addin.dll"), Path::new(r"C:\t\offtab-setup.exe"), [true, false, true], 1234).unwrap();
    assert_eq!(reg.installed_version().as_deref(), Some(env!("CARGO_PKG_VERSION")));
    assert_eq!(reg.installed_bitness(), Some(Bitness::X64));
    assert_eq!(reg.addin_load(OfficeApp::Word, Bitness::X64), AddinLoad::On);
    assert_eq!(reg.addin_load(OfficeApp::Excel, Bitness::X64), AddinLoad::Off);
    reg.unregister();
    assert_eq!(reg.installed_version(), None);
    assert_eq!(reg.addin_load(OfficeApp::Word, Bitness::X64), AddinLoad::Missing);
    reg.wipe_test_root();
}
#[test] fn master_and_choices_default_on_and_round_trip() {
    let reg = Reg::test("master_choices");
    assert!(reg.master_enabled());
    assert_eq!(reg.remembered_choices(), [true; 3]);
    reg.set_master_enabled(false).unwrap();
    reg.remember_choices([false, true, false]).unwrap();
    assert!(!reg.master_enabled());
    assert_eq!(reg.remembered_choices(), [false, true, false]);
    reg.wipe_test_root();
}
#[test] fn load_behavior_2_reads_as_disabled_by_office_and_clearing_removes_only_ours() {
    // ghi LoadBehavior=2 + hai giá trị DisabledItems (một của OffTab, một lạ) dưới khoá thử,
    // set_addin_load(Word, true) → On; clear_disabled_items → 1, giá trị lạ còn nguyên.
}
```
(Test cuối: viết thân theo chú thích, dùng các hàm ghi registry nội bộ với `reg.base`.)

- [ ] **Step 2: Chạy, xác nhận hỏng**
Run: `cargo test -p offtab-setup registry`
Expected: lỗi biên dịch (`Reg`, `addin_load_from`, … chưa có).

- [ ] **Step 3: Cài đặt** các mục trong Interfaces. Hàm đọc nội bộ: `get_reg_dword`, `get_reg_sz`, liệt kê giá trị bằng `RegEnumValueW`. Thêm feature `Win32_System_Registry` đã có.

- [ ] **Step 4: Chạy lại**
Run: `cargo test -p offtab-setup` — Expected: tất cả PASS; `reg query HKCU\Software\OffTabTest` báo không tồn tại.

- [ ] **Step 5: Commit** `feat(setup): registry layer with app choices, master switch and a test root`

---

### Task 2: Trạng thái máy và chọn trang

**Files:**
- Create: `crates/offtab-setup/src/machine.rs`
- Modify: `crates/offtab-setup/src/main.rs` (`mod machine;`)

**Interfaces:**
- Consumes: `Reg`, `OfficeApp`, `AddinLoad` (Task 1); `detect::{detect_office, Bitness, OfficeEnvironment, RejectReason}`.
- Produces:
  - `pub struct OfficeSummary { pub version: String, pub bitness: Bitness, pub apps: Vec<OfficeApp> }`
  - `pub struct Installed { pub version: String, pub bitness: Bitness, pub master: bool, pub apps: [AddinLoad; 3], pub choices: AppChoices }`
  - `pub struct MachineState { pub office: Result<OfficeSummary, String>, pub installed: Option<Installed>, pub host_running: bool }`
  - `pub enum Page { Install { can_install: bool }, Control { update_to: Option<String> } }`
  - `pub fn is_newer(candidate: &str, installed: &str) -> bool` — so sánh từng số `a.b.c` (thiếu = 0; phần không phải số = 0).
  - `pub fn choose_page(state: &MachineState, own_version: &str) -> Page` — bảng ở spec §5.1.
  - `pub fn read_machine_state(reg: &Reg, bin: &Path) -> MachineState` — "đã cài" = `reg.installed_version()` có **và** `bin/offtab.exe` tồn tại; `host_running` = có cửa sổ top-level lớp bắt đầu `OffTabFrame` của tiến trình khác tiến trình này.
  - `pub fn office_summary(env: &OfficeEnvironment) -> OfficeSummary` (map tên app "Word"/"Excel"/"PowerPoint" của `apps_found` sang `OfficeApp`, bỏ tên lạ).

- [ ] **Step 1: Viết test**

```rust
#[test] fn version_comparison() {
    assert!(is_newer("0.2.0", "0.1.9"));
    assert!(is_newer("0.10.0", "0.9.0"));
    assert!(!is_newer("0.2.0", "0.2.0"));
    assert!(!is_newer("0.1.0", "0.2"));
    assert!(is_newer("1.0", "0.9.9"));
}
#[test] fn page_choice_follows_the_spec_table() {
    // không Office → Install{can_install:false}; Office, chưa cài → Install{true};
    // đã cài "0.2.0", own "0.2.0" → Control{None}; đã cài "0.1.0", own "0.2.0" → Control{Some("0.2.0")};
    // đã cài "0.3.0", own "0.2.0" → Control{None}; đã cài + không Office → Control{None}.
}
```

- [ ] **Step 2: Chạy, xác nhận hỏng** — `cargo test -p offtab-setup machine` → lỗi biên dịch.
- [ ] **Step 3: Cài đặt** các mục trong Interfaces (`EnumWindows` + `GetClassNameW` + `GetWindowThreadProcessId`; thêm feature `Win32_UI_WindowsAndMessaging`).
- [ ] **Step 4: Chạy lại** — `cargo test -p offtab-setup` → PASS.
- [ ] **Step 5: Commit** `feat(setup): read the machine state and pick the install or control page`

---

### Task 3: Cài, cập nhật, gỡ, bật/tắt (không giao diện)

**Files:**
- Create: `crates/offtab-setup/src/install.rs`, `crates/offtab-setup/src/payload.rs` (tạm: `Payload` từ tham số, chưa nhúng)
- Modify: `crates/offtab-setup/src/main.rs` — `run_install`/`run_uninstall` cũ gọi sang `install.rs` (giữ hành vi CLI hiện tại tới Task 5).
- Modify: `crates/offtab-setup/Cargo.toml` — features `Win32_System_Com`, `Win32_UI_Shell`, `Win32_System_Threading`, `Win32_Storage_FileSystem`.

**Interfaces:**
- Consumes: Task 1, Task 2.
- Produces:
  - `pub struct Payload { pub host: &'static [u8], pub addin_x64: &'static [u8], pub addin_x86: &'static [u8] }`, `fn addin_for(&self, b: Bitness) -> &'static [u8]`, `fn is_complete(&self) -> bool` (cả ba khác rỗng).
  - `pub struct Paths { pub root: PathBuf, pub bin: PathBuf, pub start_menu_lnk: PathBuf }`; `Paths::real() -> Result<Paths, String>` (`%LOCALAPPDATA%\OffTab`, `…\bin`, `%APPDATA%\Microsoft\Windows\Start Menu\Programs\OffTab.lnk`); `Paths::under(dir: &Path) -> Paths` (test).
  - `pub enum Placed { Written, ReplacedLocked { old: PathBuf } }`
  - `pub fn place_file(bytes: &[u8], dst: &Path, stamp: u64) -> Result<Placed, String>` — ghi đè; nếu lỗi chia sẻ/quyền thì đổi tên `dst` → `dst.old-<stamp>` rồi ghi. `stamp` = giây Unix lúc gọi `install`.
  - `pub fn sweep_old_files(bin: &Path) -> usize` — xoá `*.old-*` xoá được.
  - `pub enum Stage { Copying, Registering, Shortcut, Done }`
  - `pub fn install(reg: &Reg, paths: &Paths, payload: &Payload, self_exe: &Path, office: &OfficeSummary, progress: &mut dyn FnMut(Stage)) -> Result<(), String>` — thứ tự: sweep → `create_dir_all` → `place_file` host, add-in (đúng bitness, tên `offtab_addin.dll`), `self_exe` → `bin\offtab-setup.exe` (bỏ qua nếu trùng) → `reg.register(..., load = if master { remembered } else { [false;3] }, size_kb)` → lối tắt. Lỗi ở bước chép thì chưa ghi registry.
  - `pub fn create_shortcut(lnk: &Path, target: &Path) -> Result<(), String>` (IShellLinkW + IPersistFile, CoInitializeEx apartment trên luồng gọi).
  - `pub fn stop_host(paths: &Paths)` — chạy `bin\offtab.exe --restore-all` (CREATE_NO_WINDOW) và chờ xong; không có exe thì bỏ qua.
  - `pub fn set_master(reg: &Reg, paths: &Paths, on: bool, bitness: Bitness) -> Result<(), String>` — tắt: `stop_host` → `LoadBehavior=0` cả ba → `set_master_enabled(false)`; bật: `set_master_enabled(true)` → mỗi app `LoadBehavior` theo `remembered_choices`, app bật thì `clear_disabled_items`.
  - `pub fn set_app(reg: &Reg, paths: &Paths, app: OfficeApp, on: bool, bitness: Bitness) -> Result<(), String>` — nhớ lựa chọn; nếu master bật: đặt `LoadBehavior`, bật thì `clear_disabled_items`.
  - `pub struct UninstallPlan { pub delete_now: Vec<PathBuf>, pub delete_after_exit: Vec<PathBuf> }`
  - `pub fn uninstall_plan(paths: &Paths, running_exe: &Path) -> UninstallPlan` — mọi file trong `bin\` + `root\state.json`, `state.json.tmp`, `trace.on`, `trace.log`, `addin-trace.log`; `running_exe` (nếu nằm trong `bin\`) vào `delete_after_exit`.
  - `pub fn uninstall(reg: &Reg, paths: &Paths, running_exe: &Path) -> Vec<PathBuf>` — `stop_host` → `reg.unregister()` → xoá lối tắt → xoá `delete_now` (khoá thì đổi tên `.old-*` và đưa vào sau-thoát) → `schedule_delete_after_exit` → xoá `bin\`, `root` nếu rỗng; trả về file không xoá được ngay.
  - `fn schedule_delete_after_exit(files: &[PathBuf], dirs: &[PathBuf])` — một `cmd.exe /c` ẩn, tách rời (DETACHED_PROCESS | CREATE_NO_WINDOW), chờ ~3 s (`ping -n 4 127.0.0.1 >nul`), `del /f /q` từng file, `rmdir` từng thư mục (chỉ khi rỗng). Đường dẫn trong dấu nháy kép.

- [ ] **Step 1: Viết test**

```rust
#[test] fn place_file_writes_then_overwrites() { /* ghi "a" rồi "b" → nội dung "b", Placed::Written cả hai lần */ }
#[test] fn place_file_renames_a_locked_file() {
    // mở dst bằng OpenOptions + share_mode(FILE_SHARE_READ | FILE_SHARE_DELETE) (giống DLL đang nạp),
    // place_file(b"new", dst, 42) → ReplacedLocked{old: dst.old-42}; dst đọc ra "new"; file cũ tồn tại.
}
#[test] fn sweep_removes_unlocked_old_files_only() { /* hai .old-*, một đang mở không chia sẻ delete → trả 1 */ }
#[test] fn uninstall_plan_defers_the_running_exe() {
    // Paths::under(tmp); tạo bin\offtab.exe, bin\offtab_addin.dll, bin\offtab-setup.exe, root\state.json
    // running_exe = bin\offtab-setup.exe → delete_after_exit == [bin\offtab-setup.exe]; delete_now chứa 3 file còn lại.
}
#[test] fn master_off_then_on_restores_each_apps_choice() {
    // Reg::test; register với [true,false,true]; set_master(false) → cả ba Off, master false;
    // set_master(true) → Word On, Excel Off, PowerPoint On. (Paths::under(tmp) không có offtab.exe → stop_host bỏ qua.)
}
#[test] fn app_switch_while_master_off_only_remembers() {
    // master off; set_app(Excel, true) → remembered[1]==true, addin_load(Excel)==Off.
}
#[test] fn install_into_a_temp_root_registers_and_places_files() {
    // Reg::test, Paths::under(tmp) (lối tắt ở tmp/OffTab.lnk), Payload với bytes giả.
    // Sau install: bin có 3 file, tmp/OffTab.lnk tồn tại, reg.installed_version()==CARGO_PKG_VERSION,
    // progress thấy Copying, Registering, Shortcut, Done theo thứ tự.
}
```

- [ ] **Step 2: Chạy, xác nhận hỏng** — `cargo test -p offtab-setup install` → lỗi biên dịch.
- [ ] **Step 3: Cài đặt** theo Interfaces.
- [ ] **Step 4: Chạy lại** — `cargo test -p offtab-setup` → PASS.
- [ ] **Step 5: Commit** `feat(setup): install, update, uninstall and on/off without a UI`

---

### Task 4: Nhúng payload, icon, manifest, script build bản phát hành

**Files:**
- Create: `crates/offtab-setup/build.rs`, `crates/offtab-setup/src/ui/icon_art.rs`, `scripts/build-release.ps1`
- Modify: `crates/offtab-setup/src/payload.rs` (`pub fn embedded() -> Payload`), `crates/offtab-setup/Cargo.toml` (`[build-dependencies] tiny-skia = "0.11"`, `[dependencies] tiny-skia = "0.11"`)

**Interfaces:**
- Produces:
  - `payload::embedded() -> Payload` — `include_bytes!` qua file `OUT_DIR/payload.rs` do `build.rs` sinh.
  - `ui::icon_art::render(size: u32) -> tiny_skia::Pixmap` và `RESOURCE_SIZES: [u32; 6] = [16, 20, 24, 32, 48, 256]` — dùng chung cho `.res` và cửa sổ.
  - `scripts/build-release.ps1` → `dist\OffTab-Setup.exe`.

Quy tắc `build.rs`:
- Payload đọc từ `OFFTAB_PAYLOAD_DIR` (mặc định `<workspace>/target/payload`): `offtab.exe`, `offtab_addin_x64.dll`, `offtab_addin_x86.dll`. `cargo:rerun-if-changed` cho từng file và `rerun-if-env-changed=OFFTAB_PAYLOAD_DIR`.
- Thiếu file: profile `release` → `panic!` với thông báo "chạy scripts/build-release.ps1"; profile khác → sinh slice rỗng (để `cargo test`/`cargo build` thường vẫn chạy). `Payload::is_complete()` false thì giao diện khoá nút Cài đặt và CLI `--install` báo lỗi "bản build này thiếu payload".
- `.res` (như `D:\Code\windock\build.rs`, chép `encode_icon_dib` và `build_res_file`): nhóm icon id 1 từ `icon_art::render` ở `RESOURCE_SIZES`, và `RT_MANIFEST` id 1 với: `<requestedExecutionLevel level="asInvoker" uiAccess="false"/>`, `<dpiAwareness>PerMonitorV2</dpiAwareness>` + `<dpiAware>true/pm</dpiAware>`, dependency `Microsoft.Windows.Common-Controls` 6.0.0.0, `supportedOS` Windows 10/11 `{8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a}`, `<activeCodePage>UTF-8</activeCodePage>`. Link bằng `cargo:rustc-link-arg-bin=offtab-setup=<res>`.
- Icon: hình Fluent một nguồn — ô bo góc màu xanh Office (#2B7CD3 → #185ABD) với ba thẻ tab trắng phía trên; builder vẽ chi tiết.

`scripts/build-release.ps1` (PowerShell, `$ErrorActionPreference='Stop'`):
1. `cargo build --release -p offtab-host`
2. `cargo build --release -p offtab-addin --target x86_64-pc-windows-msvc`; `… --target i686-pc-windows-msvc`
3. Chép vào `target\payload\` với tên `offtab.exe`, `offtab_addin_x64.dll`, `offtab_addin_x86.dll`.
4. `cargo build --release -p offtab-setup`; chép `target\release\offtab-setup.exe` → `dist\OffTab-Setup.exe`; in kích thước và SHA-256.

- [ ] **Step 1: Viết test** — `payload::tests::embedded_payload_is_all_or_nothing` (`let p = embedded(); assert!(p.is_complete() || (p.host.is_empty() && p.addin_x64.is_empty() && p.addin_x86.is_empty()))`), `icon_art::tests::renders_every_resource_size` (mỗi size trả pixmap đúng kích thước, có điểm ảnh không trong suốt).
- [ ] **Step 2: Chạy, xác nhận hỏng** — `cargo test -p offtab-setup payload icon_art` → lỗi biên dịch.
- [ ] **Step 3: Cài đặt** `build.rs`, `icon_art.rs`, `payload::embedded`, script.
- [ ] **Step 4: Kiểm**
  - `cargo test -p offtab-setup` → PASS.
  - `powershell -File scripts/build-release.ps1` → `dist\OffTab-Setup.exe` tồn tại, cỡ 1–5 MB.
  - Không UAC: từ PowerShell thường, `Start-Process dist\OffTab-Setup.exe -ArgumentList '--check' -Wait -PassThru` → `ExitCode 0` và trong lúc chạy không có tiến trình `consent.exe`. Đọc lại manifest đã nhúng: `[IO.File]::ReadAllBytes` của exe chứa chuỗi `asInvoker` và `PerMonitorV2`.
- [ ] **Step 5: Commit** `build(setup): embed host and add-ins, app icon and manifest; release script`

---

### Task 5: Dòng lệnh mới, subsystem `windows`

**Files:**
- Modify: `crates/offtab-setup/src/main.rs`
- Create: `crates/offtab-setup/src/cli.rs`

**Interfaces:**
- Consumes: Task 1–4.
- Produces:
  - `pub enum Cmd { Gui { start: GuiStart }, Install { yes: bool }, Uninstall { yes: bool }, Check, Enable { app: Option<OfficeApp> }, Disable { app: Option<OfficeApp> }, Help }`, `pub enum GuiStart { Auto, Install, UninstallConfirm }`.
  - `pub fn parse(args: &[String]) -> Result<Cmd, String>` — không tham số → `Gui{Auto}`; `--install` → `Install{yes}` nếu có `--yes`/`-y` ngược lại `Gui{Install}`; `--uninstall` tương tự (`Gui{UninstallConfirm}`); `--check`; `--enable`/`--disable` [`--app word|excel|powerpoint`]; `-h`/`--help`; tham số lạ → `Err("tham số không hợp lệ: …")`.
  - `pub fn run(cmd: Cmd) -> ExitCode` cho các lệnh không giao diện; `Gui{..}` gọi `ui::run(start)` (Task 7; tới đó tạm in "giao diện chưa có" và thoát 1).
- `#![windows_subsystem = "windows"]` trong `main.rs`; khi lệnh không phải `Gui`: `AttachConsole(ATTACH_PARENT_PROCESS)` trước khi in (feature `Win32_System_Console` có sẵn). Bỏ hỏi `[Y/n]` và `pause_if_interactive`.

- [ ] **Step 1: Viết test** `cli::tests::parses_every_form` — bảng: `[]`→`Gui{Auto}`, `["--install"]`→`Gui{Install}`, `["--install","--yes"]`→`Install{yes:true}`, `["--uninstall","-y"]`→`Uninstall{yes:true}`, `["--uninstall"]`→`Gui{UninstallConfirm}`, `["--disable","--app","excel"]`→`Disable{Some(Excel)}`, `["--enable"]`→`Enable{None}`, `["--app","word"]`→`Err`, `["--bogus"]`→`Err`.
- [ ] **Step 2: Chạy, xác nhận hỏng** — `cargo test -p offtab-setup cli` → lỗi biên dịch.
- [ ] **Step 3: Cài đặt.**
- [ ] **Step 4: Chạy lại** `cargo test -p offtab-setup` → PASS; `cargo build -p offtab-setup` rồi `target\debug\offtab-setup.exe --check` in môi trường Office ra console đang mở.
- [ ] **Step 5: Commit** `feat(setup): new command line, windows subsystem`

---

### Task 6: Mô hình giao diện thuần (sự kiện → lệnh) và bố cục

**Files:**
- Create: `crates/offtab-setup/src/ui/mod.rs`, `ui/model.rs`, `ui/layout.rs`, `ui/strings.rs`

**Interfaces:**
- Consumes: `MachineState`, `Page`, `OfficeApp`, `AddinLoad` (Task 1–2); `GuiStart` (Task 5).
- Produces:
  - `pub enum Screen { Install, Installing(Stage), InstallFailed(String), InstallDone, Control, Working, Confirm, Uninstalling, Uninstalled { leftovers: usize }, Error(String) }`
  - `pub enum Target { Install, Retry, Done, Update, Master, App(OfficeApp), Uninstall, ConfirmUninstall, CancelUninstall, Close, Minimize }`
  - `pub enum UiEvent { Click(Target), Key(KeyIntent), Progress(Stage), InstallFinished(Result<(), String>), JobFinished(Result<(), String>), UninstallFinished(usize), StateRefreshed(MachineState), Activated }`, `pub enum KeyIntent { Next, Prev, Activate, Escape }`
  - `pub enum Command { Install, SetMaster(bool), SetApp(OfficeApp, bool), Uninstall, Refresh, Quit, Minimize }`
  - `pub struct Model { pub screen: Screen, pub state: MachineState, pub focus: Option<Target>, own_version: String }`; `Model::new(state, own_version, start: GuiStart) -> Model`; `fn handle(&mut self, ev: UiEvent) -> Vec<Command>`; `fn targets(&self) -> Vec<Target>` (thứ tự Tab); `fn busy(&self) -> bool` (Installing/Working/Uninstalling).
  - `ui::layout`: `pub struct R { pub x: f32, pub y: f32, pub w: f32, pub h: f32 }`; `pub const WINDOW_W: f32 = 560.0; pub const WINDOW_H: f32 = 600.0; pub const TITLE_H: f32 = 32.0;` `pub fn layout(model: &Model, scale: f32) -> Vec<(Target, R)>` (vùng bấm, tính cả nút ─/✕) và `pub fn hit(rects: &[(Target, R)], x: f32, y: f32) -> Option<Target>`.
  - Số đo (logical, nhân `scale` rồi làm tròn): lề cửa sổ 24; thẻ cao tối thiểu 68, đệm trong 16, khoảng giữa thẻ cùng nhóm 4, giữa nhóm 16; công tắc 40×20 cách mép phải thẻ 16; nút cao 32, rộng tối thiểu 120; nút ─/✕ 46×32 ở góc phải trên.
  - `strings.rs`: mọi chữ trên giao diện, đúng giọng spec §5.2 (ví dụ `INSTALL = "Cài đặt"`, `INSTALL_DONE = "Đã cài xong. Mở Word, Excel hoặc PowerPoint để thấy thanh tab."`, `CONFIRM_TITLE = "Gỡ OffTab?"`, `CONFIRM_BODY = "Cửa sổ Office sẽ trở lại bình thường. Tài liệu không bị ảnh hưởng."`, `STATUS_RUNNING = "Đang chạy"`, `STATUS_IDLE = "Chưa chạy — sẽ bật khi mở Office"`, `STATUS_OFF = "Đang tắt"`, `APP_PENDING = "Có hiệu lực khi mở lại {app}"`, `DISABLED_BY_OFFICE = "Office đã tắt OffTab sau một lỗi"`, `UPDATE_AVAILABLE = "Có bản mới {v}"`).

Luật chuyển (model):
- `Gui{Auto}` → theo `choose_page`; `Gui{Install}` → `Install`; `Gui{UninstallConfirm}` → `Confirm` (nếu chưa cài thì `Install`).
- `Click(Install)`/`Click(Update)`/`Click(Retry)` → `Installing(Copying)` + `[Install]`; `InstallFinished(Ok)` → `InstallDone` + `[Refresh]`; `Err(e)` → `InstallFailed(e)`. `Click(Done)` → `Control`.
- `Click(Master)` → `Working` + `[SetMaster(!master)]`; `Click(App(a))` (chỉ khi master bật) → `Working` + `[SetApp(a, !on)]`; `JobFinished(_)` → `Control` + `[Refresh]` (lỗi → `Error(e)` có nút Done về `Control`).
- `Click(Uninstall)` → `Confirm`; `ConfirmUninstall` → `Uninstalling` + `[Uninstall]`; `CancelUninstall`/`Key(Escape)` → `Control`; `UninstallFinished(n)` → `Uninstalled{leftovers:n}`; ở đó `Click(Close)` → `[Quit]`.
- Khi `busy()`: mọi `Click` trừ `Minimize` và mọi `Key` bị bỏ qua (Review Focus 5). `Click(Close)` khi busy bị bỏ qua.
- `Activated` (không busy) → `[Refresh]`; `StateRefreshed(s)` → cập nhật `state` (không đổi màn trừ khi `Control` mà máy không còn cài → `Install`).
- Phím: `Next`/`Prev` xoay `focus` theo `targets()`; `Activate` = `Click(focus)`.

- [ ] **Step 1: Viết test** (`ui/model.rs`, `ui/layout.rs`):
  - `fresh_machine_opens_install_then_done_then_control`
  - `older_install_shows_update_and_update_runs_install`
  - `master_off_sends_set_master_false_and_refreshes_after`
  - `app_switch_is_ignored_while_master_is_off`
  - `input_is_ignored_while_working` (Working: Click(App), Click(Close), Key(Activate) → không lệnh, màn giữ nguyên)
  - `uninstall_needs_confirmation_and_escape_cancels`
  - `uninstall_flag_opens_the_confirmation`
  - `tab_order_walks_every_control_and_wraps`
  - `layout_fits_and_never_overlaps_at_common_scales` — với `scale` ∈ {1.0, 1.25, 1.5, 2.0} và các màn (Install, Control có/không banner, 1–3 app, Confirm): mọi `R` nằm trong `WINDOW_W*scale × WINDOW_H*scale`, không hai vùng bấm nào chồng nhau.
  - `hit_finds_the_toggle_of_each_app`
- [ ] **Step 2: Chạy, xác nhận hỏng** — `cargo test -p offtab-setup ui::` → lỗi biên dịch.
- [ ] **Step 3: Cài đặt.**
- [ ] **Step 4: Chạy lại** — `cargo test -p offtab-setup` → PASS.
- [ ] **Step 5: Commit** `feat(setup): UI model and layout, pure and tested`

---

### Task 7: Cửa sổ Windows 11 — vẽ, Mica, sáng/tối, DPI, bàn phím, luồng phụ

**Files:**
- Create: `crates/offtab-setup/src/ui/gfx.rs`, `ui/text.rs` (chép từ WinDock `src/gfx.rs`, `src/text.rs`, bỏ phần không dùng: `downscale_pixmap`, `style_popup_acrylic`, `dump_png`, `copy_pixmap`, …), `ui/theme.rs`, `ui/paint.rs`, `ui/window.rs`
- Modify: `crates/offtab-setup/Cargo.toml` — `windows-numerics = "0.3"`, features `Win32_Graphics_Gdi`, `Win32_Graphics_Dwm`, `Win32_Graphics_Direct2D`, `Win32_Graphics_Direct2D_Common`, `Win32_Graphics_DirectWrite`, `Win32_Graphics_Dxgi_Common`, `Win32_UI_HiDpi`, `Win32_UI_Input_KeyboardAndMouse`, `Win32_System_LibraryLoader`.
- Modify: `crates/offtab-setup/src/cli.rs` — `Gui{..}` gọi `ui::run(start)`.

**Interfaces:**
- Consumes: `Model`, `UiEvent`, `Command`, `layout`, `strings` (Task 6); `install::*`, `machine::*` (Task 2–3); `payload::embedded()`, `icon_art::render` (Task 4).
- Produces:
  - `pub fn run(start: GuiStart) -> ExitCode` — mutex có tên `Local\OffTab.Setup.UI`; đã có thì `FindWindowW("OffTabSetupWindow")` → `SetForegroundWindow` (khôi phục nếu thu nhỏ) và thoát 0. Khi máy đã cài, gọi `install::sweep_old_files(bin)` ở luồng phụ lúc mở (spec §5.4 bước 3).
  - `ui::theme`: `pub struct Palette { … }`, `pub fn palette(dark: bool) -> Palette`, `pub fn system_dark() -> bool` (`HKCU\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize\AppsUseLightTheme` == 0). Tối: token của `D:\Code\windock\src\theme.rs`. Sáng (WinUI light): chữ chính `[0,0,0,228]`, phụ `[0,0,0,158]`, ba `[0,0,0,114]`, mờ `[0,0,0,92]`; thẻ `[255,255,255,179]`, viền thẻ `[0,0,0,15]`; control `[255,255,255,179]`, viền control `[0,0,0,15]`; hover `[0,0,0,9]`, nhấn `[0,0,0,6]`; nền dự phòng `#F3F3F3`.
  - `ui::paint`: `pub fn paint(pm: &mut tiny_skia::PixmapMut, model: &Model, rects: &[(Target, R)], hover: Option<Target>, pressed: Option<Target>, pal: &Palette, accent: Rgba, scale: f32)` — vẽ thẻ, công tắc (hàm `draw_win11_switch` của WinDock, màu lấy từ `pal`), nút chính màu nhấn, nút phụ, thanh tiến trình mảnh không xác định (vẽ tĩnh 3 chấm/vạch, không timer), hộp xác nhận (nền phủ `[0,0,0,77]`, khung bo 8), viền focus 2 px, nút ─/✕ (✕ hover `[196,43,28,255]` chữ trắng).
- Cửa sổ:
  - Lớp `OffTabSetupWindow`, `WS_OVERLAPPED|WS_CAPTION|WS_SYSMENU|WS_MINIMIZEBOX`, cỡ `WINDOW_W×WINDOW_H` logical theo DPI màn đang đặt, giữa màn chính.
  - Mica: `DWMWA_SYSTEMBACKDROP_TYPE = DWMSBT_TABBEDWINDOW` (dự phòng `DWMSBT_MAINWINDOW`, rồi màu đặc), `DWMWA_USE_IMMERSIVE_DARK_MODE` theo `system_dark()`, bo góc `DWMWCP_ROUND`, mở rộng khung vào toàn vùng client (`DwmExtendFrameIntoClientArea(-1)`), `WM_NCCALCSIZE` bỏ caption, `WM_NCHITTEST` trả `HTCAPTION` ở thanh tiêu đề trừ nút ─/✕. Trình bày bằng `gfx::Canvas`/`blit` như WinDock (`present`).
  - `WM_DPICHANGED` → dùng rect đề xuất, tính lại `layout`. `WM_SETTINGCHANGE` với `"ImmersiveColorSet"` → đổi palette và chế độ tối DWM, vẽ lại. Màu nhấn đọc lại ở `WM_DWMCOLORIZATIONCOLORCHANGED`.
  - Chuột: hover/pressed theo `hit`; nhả chuột trên cùng mục đã nhấn → `UiEvent::Click`. Bàn phím: Tab/Shift+Tab/Enter/Space/Esc → `KeyIntent`. `WM_ACTIVATE` (kích hoạt) → `UiEvent::Activated`.
  - `Command` nặng (`Install`, `SetMaster`, `SetApp`, `Uninstall`, `Refresh`) chạy trên **một** luồng phụ (kênh `mpsc`), kết quả gửi về bằng `PostMessageW(WM_APP+1)` + hàng đợi; luồng giao diện không chặn. `Quit` → `DestroyWindow`; `Minimize` → `ShowWindow(SW_MINIMIZE)`. Luồng phụ gọi `CoInitializeEx` cho lối tắt.
  - Icon cửa sổ: `LoadImageW` từ resource id 1 (16 và 32 theo DPI).

- [ ] **Step 1: Viết test** — `theme::tests::light_and_dark_palettes_keep_text_readable` (độ chênh alpha chữ chính so với nền thẻ ≥ 150 ở cả hai), `paint::tests::paints_every_screen_without_panicking` (pixmap 1120×1200 ở scale 2.0 cho mỗi `Screen`, có điểm ảnh khác trong suốt).
- [ ] **Step 2: Chạy, xác nhận hỏng** — `cargo test -p offtab-setup theme paint` → lỗi biên dịch.
- [ ] **Step 3: Cài đặt.**
- [ ] **Step 4: Kiểm**
  - `cargo test -p offtab-setup` → PASS; `cargo clippy -p offtab-setup --all-targets` → không cảnh báo.
  - Chạy `target\debug\offtab-setup.exe` (payload rỗng ở debug → nút Cài đặt khoá kèm dòng báo): cửa sổ hiện, chụp bằng `Shot` ở màn 200%; đổi Windows sang sáng rồi tối, chụp lại. So bằng mắt với WinDock (`D:\Code\windock`, cửa sổ Settings).
- [ ] **Step 5: Commit** `feat(setup): Windows 11 style window for install and control`

---

### Task 8: Thử thật, tài liệu, gỡ bản cũ

**Files:**
- Modify: `docs/TRANG-THAI.md` (mục Cài đặt: `OffTab-Setup.exe`, công tắc, lệnh CLI mới), `README.md` nếu có (chưa có thì bỏ qua)
- Create: `docs/kiem-thu/bang-kiem-setup-<ngày>.md`

- [ ] **Step 1:** `powershell -File scripts/build-release.ps1`.
- [ ] **Step 2 (hỏi người dùng trước khi đóng Office):** cài đè lên bản dev đang có bằng `dist\OffTab-Setup.exe` → trang Điều khiển có "Có bản mới 0.2.0" (bản đang cài ghi 0.1.0) → Cập nhật **khi Word đang mở** (sandbox) → không lỗi, có file `.old-*`, Word vẫn chạy; mở lại Word → thanh tab có, `.old-*` được dọn ở lần mở setup sau.
- [ ] **Step 3:** Tắt tổng khi Word mở → cửa sổ Word về bình thường ngay, `LoadBehavior=0` cả ba; bật lại → về 3 theo lựa chọn; tắt riêng Excel → dòng phụ "Có hiệu lực khi mở lại Excel".
- [ ] **Step 4:** Gỡ từ Start menu (exe trong `bin\` đang chạy) → registry, lối tắt hết ngay; sau ~5 s `bin\` trống/không còn. Cài lại; gỡ từ Settings → Installed apps → mở thẳng hộp xác nhận.
- [ ] **Step 5:** `--install --yes`, `--disable --app excel`, `--enable`, `--uninstall --yes` từ PowerShell: mã thoát 0, in kết quả.
- [ ] **Step 6:** Ghi bảng kiểm (Đạt/không, ảnh chụp tên file), cập nhật TRANG-THAI, nêu rõ không thử được Office 32-bit và Windows 10.
- [ ] **Step 7: Commit** `docs: OffTab Setup checklist and status`
