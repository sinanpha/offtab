//! Cài, cập nhật, gỡ và bật/tắt OffTab (không giao diện).

use std::fs;
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};

use windows::core::{Interface, PCWSTR};
use windows::Win32::System::Com::{
    CoCreateInstance, CoInitializeEx, CoUninitialize, IPersistFile, CLSCTX_INPROC_SERVER,
    COINIT_APARTMENTTHREADED,
};
use windows::Win32::System::Threading::CREATE_NO_WINDOW;
use windows::Win32::UI::Shell::{IShellLinkW, ShellLink};

use crate::detect::Bitness;
use crate::machine::OfficeSummary;
use crate::payload::Payload;
use crate::registry::{AddinLoad, OfficeApp, Reg};

const HOST_EXE: &str = "offtab.exe";
pub(crate) const ADDIN_DLL: &str = "offtab_addin.dll";
const SETUP_EXE: &str = "offtab-setup.exe";

pub struct Paths {
    pub root: PathBuf,
    pub bin: PathBuf,
    pub start_menu_lnk: PathBuf,
}

impl Paths {
    pub fn real() -> Result<Paths, String> {
        let local = std::env::var_os("LOCALAPPDATA")
            .ok_or_else(|| "Không tìm thấy biến môi trường LOCALAPPDATA.".to_string())?;
        let roaming = std::env::var_os("APPDATA")
            .ok_or_else(|| "Không tìm thấy biến môi trường APPDATA.".to_string())?;
        let root = PathBuf::from(local).join("OffTab");
        Ok(Paths {
            bin: root.join("bin"),
            root,
            start_menu_lnk: PathBuf::from(roaming)
                .join("Microsoft")
                .join("Windows")
                .join("Start Menu")
                .join("Programs")
                .join("OffTab.lnk"),
        })
    }

    #[cfg(test)]
    pub fn under(dir: &Path) -> Paths {
        Paths {
            root: dir.to_path_buf(),
            bin: dir.join("bin"),
            start_menu_lnk: dir.join("OffTab.lnk"),
        }
    }
}

#[derive(Debug)]
pub enum Placed {
    Written,
    /// File cũ đang bị khoá nên đã đổi tên thành `<tên>.old-<stamp>` rồi ghi file mới.
    ReplacedLocked,
}

/// Ghi `bytes` vào `dst`. Nếu file đang bị khoá (DLL đang nạp), đổi tên nó thành `dst.old-<stamp>` rồi ghi.
pub fn place_file(bytes: &[u8], dst: &Path, stamp: u64) -> Result<Placed, String> {
    let first = match fs::write(dst, bytes) {
        Ok(()) => return Ok(Placed::Written),
        Err(e) => e,
    };
    if !dst.exists() {
        return Err(format!("Không ghi được '{}': {first}", dst.display()));
    }
    let mut old_name = dst.as_os_str().to_owned();
    old_name.push(format!(".old-{stamp}"));
    let old = PathBuf::from(old_name);
    fs::rename(dst, &old).map_err(|e| {
        format!(
            "Không ghi được '{}' (hãy đóng Word/Excel/PowerPoint rồi thử lại): {first}; đổi tên cũng lỗi: {e}",
            dst.display()
        )
    })?;
    if let Err(e) = fs::write(dst, bytes) {
        let _ = fs::rename(&old, dst);
        return Err(format!("Không ghi được '{}': {e}", dst.display()));
    }
    Ok(Placed::ReplacedLocked)
}

/// Xoá mọi `*.old-*` trong `bin` xoá được; trả số file đã xoá.
pub fn sweep_old_files(bin: &Path) -> usize {
    let Ok(rd) = fs::read_dir(bin) else {
        return 0;
    };
    rd.flatten()
        .filter(|e| e.file_name().to_string_lossy().contains(".old-"))
        .filter(|e| fs::remove_file(e.path()).is_ok())
        .count()
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Stage {
    Copying,
    Registering,
    Shortcut,
    Done,
}

fn unix_secs() -> u64 {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs())
        .unwrap_or(0)
}

pub fn install(
    reg: &Reg,
    paths: &Paths,
    payload: &Payload,
    self_exe: &Path,
    office: &OfficeSummary,
    progress: &mut dyn FnMut(Stage),
) -> Result<(), String> {
    progress(Stage::Copying);
    sweep_old_files(&paths.bin);
    fs::create_dir_all(&paths.bin)
        .map_err(|e| format!("Không tạo được thư mục '{}': {e}", paths.bin.display()))?;
    let stamp = unix_secs();
    let host_dst = paths.bin.join(HOST_EXE);
    let addin_dst = paths.bin.join(ADDIN_DLL);
    let setup_dst = paths.bin.join(SETUP_EXE);
    place_file(payload.host, &host_dst, stamp)?;
    place_file(payload.addin_for(office.bitness), &addin_dst, stamp)?;
    if self_exe != setup_dst {
        let bytes = fs::read(self_exe)
            .map_err(|e| format!("Không đọc được '{}': {e}", self_exe.display()))?;
        place_file(&bytes, &setup_dst, stamp)?;
    }

    progress(Stage::Registering);
    let size_kb = [&host_dst, &addin_dst, &setup_dst]
        .iter()
        .filter_map(|p| fs::metadata(p).ok())
        .map(|m| m.len())
        .sum::<u64>()
        .div_ceil(1024) as u32;
    let load = if reg.master_enabled() {
        reg.remembered_choices()
    } else {
        [false; 3]
    };
    reg.register(office.bitness, &addin_dst, &setup_dst, load, size_kb)?;
    // Office có thể đã tắt cứng add-in sau một lỗi (DisabledItems): bật lại thì phải gỡ dấu đó.
    for app in OfficeApp::ALL {
        if load[app.index()] {
            reg.clear_disabled_items(app, &addin_dst);
        }
    }

    progress(Stage::Shortcut);
    // Lối tắt chỉ là tiện ích: lỗi ở đây không làm hỏng bản cài đã đăng ký xong.
    let _ = create_shortcut(&paths.start_menu_lnk, &setup_dst);

    progress(Stage::Done);
    Ok(())
}

pub fn create_shortcut(lnk: &Path, target: &Path) -> Result<(), String> {
    if let Some(parent) = lnk.parent() {
        let _ = fs::create_dir_all(parent);
    }
    let wide = |p: &Path| -> Vec<u16> {
        use std::os::windows::ffi::OsStrExt;
        p.as_os_str().encode_wide().chain(Some(0)).collect()
    };
    let target_w = wide(target);
    let dir_w = wide(target.parent().unwrap_or(Path::new("")));
    let lnk_w = wide(lnk);
    let desc: Vec<u16> = "OffTab Setup".encode_utf16().chain(Some(0)).collect();
    unsafe {
        let hr = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
        let result = (|| -> windows::core::Result<()> {
            let link: IShellLinkW = CoCreateInstance(&ShellLink, None, CLSCTX_INPROC_SERVER)?;
            link.SetPath(PCWSTR(target_w.as_ptr()))?;
            link.SetWorkingDirectory(PCWSTR(dir_w.as_ptr()))?;
            link.SetDescription(PCWSTR(desc.as_ptr()))?;
            let file: IPersistFile = link.cast()?;
            file.Save(PCWSTR(lnk_w.as_ptr()), true)
        })();
        if hr.is_ok() {
            CoUninitialize();
        }
        result.map_err(|e| format!("Không tạo được lối tắt '{}': {e}", lnk.display()))
    }
}

/// Yêu cầu host đang chạy thoát và khôi phục mọi cửa sổ Office; chờ xong. Không có exe thì bỏ qua.
pub fn stop_host(paths: &Paths) {
    let exe = paths.bin.join(HOST_EXE);
    if !exe.is_file() {
        return;
    }
    let _ = Command::new(exe)
        .arg("--restore-all")
        .creation_flags(CREATE_NO_WINDOW.0)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .status();
}

fn apply_app(
    reg: &Reg,
    paths: &Paths,
    app: OfficeApp,
    on: bool,
    bitness: Bitness,
) -> Result<(), String> {
    // set_addin_load tạo khoá nếu thiếu (biến Missing thành Off) nên bỏ qua app chưa đăng ký.
    if reg.addin_load(app, bitness) == AddinLoad::Missing {
        return Ok(());
    }
    reg.set_addin_load(app, on, bitness)?;
    if on {
        reg.clear_disabled_items(app, &paths.bin.join(ADDIN_DLL));
    }
    Ok(())
}

pub fn set_master(reg: &Reg, paths: &Paths, on: bool, bitness: Bitness) -> Result<(), String> {
    if on {
        reg.set_master_enabled(true)?;
        let choices = reg.remembered_choices();
        for app in OfficeApp::ALL {
            apply_app(reg, paths, app, choices[app.index()], bitness)?;
        }
    } else {
        stop_host(paths);
        for app in OfficeApp::ALL {
            apply_app(reg, paths, app, false, bitness)?;
        }
        reg.set_master_enabled(false)?;
    }
    Ok(())
}

/// "Xoá thông tin cá nhân khi lưu" đang bật (có file cờ trong `root` = `%LOCALAPPDATA%\OffTab`).
pub fn strip_enabled(root: &Path) -> bool {
    offtab_core::settings::strip_flag(root).is_file()
}

/// Bật/tắt "xoá thông tin cá nhân khi lưu" bằng file cờ. Add-in kiểm file này mỗi lần Office
/// lưu nên không cần mở lại Office.
pub fn set_strip(paths: &Paths, on: bool) -> Result<(), String> {
    let flag = offtab_core::settings::strip_flag(&paths.root);
    let r = if on {
        fs::create_dir_all(&paths.root).and_then(|_| fs::write(&flag, b""))
    } else {
        match fs::remove_file(&flag) {
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => Ok(()),
            other => other,
        }
    };
    r.map_err(|e| format!("Không lưu được cài đặt ({}): {e}", flag.display()))
}

pub fn set_app(
    reg: &Reg,
    paths: &Paths,
    app: OfficeApp,
    on: bool,
    bitness: Bitness,
) -> Result<(), String> {
    let mut choices = reg.remembered_choices();
    choices[app.index()] = on;
    reg.remember_choices(choices)?;
    if reg.master_enabled() {
        apply_app(reg, paths, app, on, bitness)?;
    }
    Ok(())
}

#[derive(Debug, Default)]
pub struct UninstallPlan {
    pub delete_now: Vec<PathBuf>,
    pub delete_after_exit: Vec<PathBuf>,
}

pub fn uninstall_plan(paths: &Paths, running_exe: &Path) -> UninstallPlan {
    let is_running = |p: &Path| {
        p.to_string_lossy()
            .eq_ignore_ascii_case(&running_exe.to_string_lossy())
    };
    let mut plan = UninstallPlan::default();
    if let Ok(rd) = fs::read_dir(&paths.bin) {
        for e in rd.flatten() {
            let p = e.path();
            if !p.is_file() {
                continue;
            }
            if is_running(&p) {
                plan.delete_after_exit.push(p);
            } else {
                plan.delete_now.push(p);
            }
        }
    }
    for name in [
        "state.json",
        "state.json.tmp",
        "trace.on",
        "trace.log",
        "addin-trace.log",
        offtab_core::settings::STRIP_FLAG_FILE,
    ] {
        let p = paths.root.join(name);
        if p.is_file() {
            plan.delete_now.push(p);
        }
    }
    plan
}

/// Gỡ cài đặt; trả về các file chưa xoá được ngay (đã đưa vào hàng chờ xoá sau khi thoát).
pub fn uninstall(reg: &Reg, paths: &Paths, running_exe: &Path) -> Vec<PathBuf> {
    stop_host(paths);
    reg.unregister();
    let _ = fs::remove_file(&paths.start_menu_lnk);

    let plan = uninstall_plan(paths, running_exe);
    let mut deferred = plan.delete_after_exit;
    let stamp = unix_secs();
    for f in plan.delete_now {
        if fs::remove_file(&f).is_ok() || !f.exists() {
            continue;
        }
        let mut renamed = f.as_os_str().to_owned();
        renamed.push(format!(".old-{stamp}"));
        let renamed = PathBuf::from(renamed);
        if fs::rename(&f, &renamed).is_ok() {
            deferred.push(renamed);
        } else {
            deferred.push(f);
        }
    }
    let dirs = [paths.bin.clone(), paths.root.clone()];
    if !deferred.is_empty() {
        schedule_delete_after_exit(&deferred, &dirs);
    }
    for d in &dirs {
        let _ = fs::remove_dir(d);
    }
    deferred
}

/// Số file thật sự còn sót sau khi gỡ: bỏ exe đang chạy (nó tự bị xoá khi Setup thoát, không phải
/// sót); còn lại là file bị khoá (thường do Office đang mở) phải chờ xoá sau.
pub fn count_leftovers(deferred: &[PathBuf], running_exe: &Path) -> usize {
    deferred
        .iter()
        .filter(|f| f.as_path() != running_exe)
        .count()
}

/// Dòng lệnh `cmd` xoá các file sau khi tiến trình `pid` (chính ta) thoát: giao diện có thể mở
/// lâu sau khi gỡ, nên chờ đúng tiến trình chứ không chờ một khoảng cố định.
fn delete_after_exit_script(pid: u32, files: &[PathBuf], dirs: &[PathBuf]) -> String {
    let mut script = format!(
        "powershell -NoProfile -NonInteractive -Command \"Wait-Process -Id {pid} -ErrorAction SilentlyContinue\" & ping -n 2 127.0.0.1 >nul"
    );
    for f in files {
        script.push_str(&format!(" & del /f /q \"{}\"", f.display()));
    }
    for d in dirs {
        // rmdir không có /s: chỉ xoá khi thư mục rỗng.
        script.push_str(&format!(" & rmdir \"{}\"", d.display()));
    }
    script
}

/// Cờ tạo tiến trình cho cmd xoá-sau-khi-thoát: chỉ CREATE_NO_WINDOW. Kèm DETACHED_PROCESS thì
/// Windows bỏ qua CREATE_NO_WINDOW và các chương trình console con (powershell, ping) mở cửa sổ mới.
const DEFERRED_DELETE_FLAGS: u32 = CREATE_NO_WINDOW.0;

fn schedule_delete_after_exit(files: &[PathBuf], dirs: &[PathBuf]) {
    let script = delete_after_exit_script(std::process::id(), files, dirs);
    // Thư mục làm việc ở %TEMP% để cmd không giữ `bin\` (rmdir sẽ hỏng nếu nó là thư mục hiện hành).
    let _ = Command::new("cmd.exe")
        .current_dir(std::env::temp_dir())
        .raw_arg(format!("/c \"{script}\""))
        .creation_flags(DEFERRED_DELETE_FLAGS)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn();
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::detect::Bitness;
    use crate::machine::OfficeSummary;
    use crate::payload::Payload;
    use crate::registry::{AddinLoad, OfficeApp, Reg};
    use std::fs;
    use std::io::Read;
    use std::os::windows::fs::OpenOptionsExt;
    use std::path::PathBuf;
    use windows::Win32::Storage::FileSystem::{FILE_SHARE_DELETE, FILE_SHARE_READ};
    use windows::Win32::System::Threading::DETACHED_PROCESS;

    fn tmp(name: &str) -> PathBuf {
        let d = std::env::temp_dir().join(format!("offtab-setup-test-{name}"));
        let _ = fs::remove_dir_all(&d);
        fs::create_dir_all(&d).unwrap();
        d
    }

    #[test]
    fn deferred_delete_cmd_gets_a_hidden_console_not_a_detached_one() {
        assert_eq!(DEFERRED_DELETE_FLAGS & DETACHED_PROCESS.0, 0);
        assert_ne!(DEFERRED_DELETE_FLAGS & CREATE_NO_WINDOW.0, 0);
    }

    #[test]
    fn deferred_delete_waits_for_this_process_before_deleting() {
        let files = [PathBuf::from(r"C:\a b\offtab-setup.exe")];
        let dirs = [PathBuf::from(r"C:\a b")];
        let script = delete_after_exit_script(4242, &files, &dirs);
        let wait = script
            .find("Wait-Process -Id 4242")
            .expect("waits on the pid");
        let del = script
            .find(r#"del /f /q "C:\a b\offtab-setup.exe""#)
            .unwrap();
        let rd = script.find(r#"rmdir "C:\a b""#).unwrap();
        assert!(wait < del && del < rd, "{script}");
        assert!(!script.contains("ping -n 4"), "no fixed wait: {script}");
    }

    #[test]
    fn place_file_writes_then_overwrites() {
        let d = tmp("place_file_writes");
        let f = d.join("a.bin");
        assert!(matches!(place_file(b"a", &f, 1), Ok(Placed::Written)));
        assert!(matches!(place_file(b"b", &f, 1), Ok(Placed::Written)));
        assert_eq!(fs::read(&f).unwrap(), b"b");
        let _ = fs::remove_dir_all(&d);
    }

    #[test]
    fn place_file_renames_a_locked_file() {
        let d = tmp("place_file_locked");
        let f = d.join("x.dll");
        fs::write(&f, b"old").unwrap();
        let held = fs::OpenOptions::new()
            .read(true)
            .share_mode(FILE_SHARE_READ.0 | FILE_SHARE_DELETE.0)
            .open(&f)
            .unwrap();
        let r = place_file(b"new", &f, 42).unwrap();
        let old = d.join("x.dll.old-42");
        assert!(matches!(r, Placed::ReplacedLocked), "{r:?}");
        assert_eq!(fs::read(&f).unwrap(), b"new");
        assert!(old.exists());
        drop(held);
        let _ = fs::remove_dir_all(&d);
    }

    #[test]
    fn sweep_removes_unlocked_old_files_only() {
        let d = tmp("sweep_old");
        fs::write(d.join("a.dll.old-1"), b"1").unwrap();
        fs::write(d.join("b.dll.old-2"), b"2").unwrap();
        fs::write(d.join("keep.dll"), b"k").unwrap();
        let mut held = fs::OpenOptions::new()
            .read(true)
            .share_mode(FILE_SHARE_READ.0)
            .open(d.join("b.dll.old-2"))
            .unwrap();
        let mut s = String::new();
        held.read_to_string(&mut s).unwrap();
        assert_eq!(sweep_old_files(&d), 1);
        assert!(!d.join("a.dll.old-1").exists());
        assert!(d.join("b.dll.old-2").exists());
        assert!(d.join("keep.dll").exists());
        drop(held);
        let _ = fs::remove_dir_all(&d);
    }

    #[test]
    fn strip_switch_writes_a_flag_file_that_uninstall_removes() {
        let d = tmp("strip_flag");
        let paths = Paths::under(&d);
        fs::create_dir_all(&paths.root).unwrap();
        assert!(!strip_enabled(&paths.root));
        set_strip(&paths, true).unwrap();
        assert!(strip_enabled(&paths.root));
        let flag = offtab_core::settings::strip_flag(&paths.root);
        assert!(flag.is_file());
        let plan = uninstall_plan(&paths, &paths.bin.join("offtab-setup.exe"));
        assert!(plan.delete_now.contains(&flag));
        set_strip(&paths, false).unwrap();
        assert!(!strip_enabled(&paths.root));
        set_strip(&paths, false).unwrap();
        let _ = fs::remove_dir_all(&d);
    }

    #[test]
    fn uninstall_plan_defers_the_running_exe() {
        let d = tmp("uninstall_plan");
        let paths = Paths::under(&d);
        fs::create_dir_all(&paths.bin).unwrap();
        for n in ["offtab.exe", "offtab_addin.dll", "offtab-setup.exe"] {
            fs::write(paths.bin.join(n), b"x").unwrap();
        }
        fs::write(paths.root.join("state.json"), b"{}").unwrap();
        let running = paths.bin.join("offtab-setup.exe");
        let plan = uninstall_plan(&paths, &running);
        assert_eq!(plan.delete_after_exit, vec![running.clone()]);
        assert_eq!(plan.delete_now.len(), 3);
        assert!(plan.delete_now.contains(&paths.bin.join("offtab.exe")));
        assert!(plan
            .delete_now
            .contains(&paths.bin.join("offtab_addin.dll")));
        assert!(plan.delete_now.contains(&paths.root.join("state.json")));
        assert!(!plan.delete_now.contains(&running));
        let _ = fs::remove_dir_all(&d);
    }

    #[test]
    fn master_off_then_on_restores_each_apps_choice() {
        let d = tmp("master_toggle");
        let paths = Paths::under(&d);
        let reg = Reg::test("master_toggle");
        reg.register(
            Bitness::X64,
            &paths.bin.join("offtab_addin.dll"),
            &paths.bin.join("offtab-setup.exe"),
            [true, false, true],
            1,
        )
        .unwrap();
        // register chỉ đặt LoadBehavior; lựa chọn nhớ được lưu riêng.
        reg.remember_choices([true, false, true]).unwrap();
        set_master(&reg, &paths, false, Bitness::X64).unwrap();
        for app in OfficeApp::ALL {
            assert_eq!(reg.addin_load(app, Bitness::X64), AddinLoad::Off);
        }
        assert!(!reg.master_enabled());
        set_master(&reg, &paths, true, Bitness::X64).unwrap();
        assert!(reg.master_enabled());
        assert_eq!(reg.addin_load(OfficeApp::Word, Bitness::X64), AddinLoad::On);
        assert_eq!(
            reg.addin_load(OfficeApp::Excel, Bitness::X64),
            AddinLoad::Off
        );
        assert_eq!(
            reg.addin_load(OfficeApp::PowerPoint, Bitness::X64),
            AddinLoad::On
        );
        reg.unregister();
        reg.wipe_test_root();
        let _ = fs::remove_dir_all(&d);
    }

    #[test]
    fn app_switch_while_master_off_only_remembers() {
        let d = tmp("app_switch_master_off");
        let paths = Paths::under(&d);
        let reg = Reg::test("app_switch_master_off");
        reg.register(
            Bitness::X64,
            &paths.bin.join("offtab_addin.dll"),
            &paths.bin.join("offtab-setup.exe"),
            [true, false, true],
            1,
        )
        .unwrap();
        set_master(&reg, &paths, false, Bitness::X64).unwrap();
        set_app(&reg, &paths, OfficeApp::Excel, true, Bitness::X64).unwrap();
        assert!(reg.remembered_choices()[1]);
        assert_eq!(
            reg.addin_load(OfficeApp::Excel, Bitness::X64),
            AddinLoad::Off
        );
        reg.unregister();
        reg.wipe_test_root();
        let _ = fs::remove_dir_all(&d);
    }

    #[test]
    fn install_into_a_temp_root_registers_and_places_files() {
        let d = tmp("install_temp_root");
        let paths = Paths::under(&d);
        let reg = Reg::test("install_temp_root");
        let payload = Payload {
            host: b"host",
            addin_x64: b"addin64",
            addin_x86: b"addin86",
        };
        let self_exe = d.join("src-setup.exe");
        fs::write(&self_exe, b"setup").unwrap();
        let office = OfficeSummary {
            version: "16.0".into(),
            bitness: Bitness::X64,
            apps: vec![OfficeApp::Word],
        };
        let mut seen = Vec::new();
        install(&reg, &paths, &payload, &self_exe, &office, &mut |s| {
            seen.push(s)
        })
        .unwrap();
        assert_eq!(
            seen,
            vec![
                Stage::Copying,
                Stage::Registering,
                Stage::Shortcut,
                Stage::Done
            ]
        );
        assert_eq!(fs::read(paths.bin.join("offtab.exe")).unwrap(), b"host");
        assert_eq!(
            fs::read(paths.bin.join("offtab_addin.dll")).unwrap(),
            b"addin64"
        );
        assert_eq!(
            fs::read(paths.bin.join("offtab-setup.exe")).unwrap(),
            b"setup"
        );
        assert!(paths.start_menu_lnk.exists());
        assert_eq!(
            reg.installed_version().as_deref(),
            Some(env!("CARGO_PKG_VERSION"))
        );
        reg.unregister();
        reg.wipe_test_root();
        let _ = fs::remove_dir_all(&d);
    }

    #[test]
    fn install_clears_office_disabled_items_for_apps_that_end_up_on() {
        let d = tmp("install_clears_disabled");
        let paths = Paths::under(&d);
        let reg = Reg::test("install_clears_disabled");
        let dll = paths.bin.join("offtab_addin.dll");
        reg.register(
            Bitness::X64,
            &dll,
            &paths.bin.join("offtab-setup.exe"),
            [true, true, true],
            1,
        )
        .unwrap();
        reg.remember_choices([true, false, true]).unwrap();
        for app in OfficeApp::ALL {
            reg.put_disabled_item_for_test(app, "ours", &dll);
        }
        let payload = Payload {
            host: b"host",
            addin_x64: b"addin64",
            addin_x86: b"addin86",
        };
        let self_exe = d.join("src-setup.exe");
        fs::write(&self_exe, b"setup").unwrap();
        let office = OfficeSummary {
            version: "16.0".into(),
            bitness: Bitness::X64,
            apps: vec![OfficeApp::Word],
        };
        install(&reg, &paths, &payload, &self_exe, &office, &mut |_| {}).unwrap();
        assert!(!reg.disabled_by_office(OfficeApp::Word, &dll));
        assert!(
            reg.disabled_by_office(OfficeApp::Excel, &dll),
            "off app keeps it"
        );
        assert!(!reg.disabled_by_office(OfficeApp::PowerPoint, &dll));
        reg.unregister();
        reg.wipe_test_root();
        let _ = fs::remove_dir_all(&d);
    }

    #[test]
    fn leftovers_ignore_the_running_exe() {
        let exe = PathBuf::from(r"C:\x\bin\offtab-setup.exe");
        let dll = PathBuf::from(r"C:\x\bin\offtab_addin.dll.old-1");
        assert_eq!(count_leftovers(std::slice::from_ref(&exe), &exe), 0);
        assert_eq!(count_leftovers(&[exe.clone(), dll.clone()], &exe), 1);
        assert_eq!(count_leftovers(&[dll], &exe), 1);
        assert_eq!(count_leftovers(&[], &exe), 0);
    }
}
