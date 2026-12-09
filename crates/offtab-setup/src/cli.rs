//! Dòng lệnh của `offtab-setup.exe` (subsystem `windows`: gắn vào console của tiến trình cha).

use std::process::ExitCode;

use windows::core::w;
use windows::Win32::System::Console::{AttachConsole, SetConsoleOutputCP, ATTACH_PARENT_PROCESS};
use windows::Win32::UI::WindowsAndMessaging::{MessageBoxW, MB_ICONINFORMATION, MB_OK};

use crate::detect::{detect_office, OfficeEnvironment};
use crate::install::{self, Paths, Stage};
use crate::registry::{OfficeApp, Reg};
use crate::{machine, payload};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum GuiStart {
    Auto,
    Install,
    UninstallConfirm,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Cmd {
    Gui { start: GuiStart },
    Install { yes: bool },
    Uninstall { yes: bool },
    Check,
    Enable { app: Option<OfficeApp> },
    Disable { app: Option<OfficeApp> },
    Help,
}

pub fn parse(args: &[String]) -> Result<Cmd, String> {
    let mut install = false;
    let mut uninstall = false;
    let mut check = false;
    let mut enable = false;
    let mut disable = false;
    let mut help = false;
    let mut yes = false;
    let mut app: Option<OfficeApp> = None;

    let mut it = args.iter();
    while let Some(a) = it.next() {
        match a.as_str() {
            "--install" => install = true,
            "--uninstall" => uninstall = true,
            "--check" => check = true,
            "--enable" => enable = true,
            "--disable" => disable = true,
            "-h" | "--help" => help = true,
            "--yes" | "-y" => yes = true,
            "--app" => {
                let v = it
                    .next()
                    .ok_or_else(|| "tham số không hợp lệ: --app cần giá trị".to_string())?;
                app = Some(match v.to_ascii_lowercase().as_str() {
                    "word" => OfficeApp::Word,
                    "excel" => OfficeApp::Excel,
                    "powerpoint" => OfficeApp::PowerPoint,
                    _ => return Err(format!("tham số không hợp lệ: --app {v}")),
                });
            }
            other => return Err(format!("tham số không hợp lệ: {other}")),
        }
    }

    if help {
        return Ok(Cmd::Help);
    }
    if app.is_some() && !(enable || disable) {
        return Err("tham số không hợp lệ: --app chỉ dùng với --enable hoặc --disable".into());
    }
    let modes = [install, uninstall, check, enable, disable]
        .iter()
        .filter(|m| **m)
        .count();
    if modes > 1 {
        return Err("tham số không hợp lệ: chỉ được chọn một lệnh".into());
    }
    Ok(if install {
        if yes {
            Cmd::Install { yes }
        } else {
            Cmd::Gui {
                start: GuiStart::Install,
            }
        }
    } else if uninstall {
        if yes {
            Cmd::Uninstall { yes }
        } else {
            Cmd::Gui {
                start: GuiStart::UninstallConfirm,
            }
        }
    } else if check {
        Cmd::Check
    } else if enable {
        Cmd::Enable { app }
    } else if disable {
        Cmd::Disable { app }
    } else if yes {
        return Err("tham số không hợp lệ: --yes chỉ dùng với --install hoặc --uninstall".into());
    } else {
        Cmd::Gui {
            start: GuiStart::Auto,
        }
    })
}

/// Điểm vào: phân tích tham số rồi chạy.
pub fn main_entry() -> ExitCode {
    let args: Vec<String> = std::env::args().skip(1).collect();
    match parse(&args) {
        Ok(cmd) => run(cmd),
        Err(msg) => {
            attach_console();
            eprintln!("{msg}\n");
            print_usage();
            ExitCode::from(2)
        }
    }
}

/// Subsystem `windows` không có console: gắn vào console của shell đã chạy ta (nếu có).
fn attach_console() {
    unsafe {
        if AttachConsole(ATTACH_PARENT_PROCESS).is_ok() {
            let _ = SetConsoleOutputCP(65001);
            // Dấu nhắc của shell đã in sẵn: xuống dòng để kết quả không dính vào nó.
            println!();
        }
    }
}

pub fn run(cmd: Cmd) -> ExitCode {
    if let Cmd::Gui { .. } = cmd {
        // Task 7 thay bằng `ui::run(start)`.
        unsafe {
            MessageBoxW(
                None,
                w!("Giao diện chưa có trong bản build này."),
                w!("OffTab Setup"),
                MB_OK | MB_ICONINFORMATION,
            );
        }
        return ExitCode::from(1);
    }
    attach_console();
    match cmd {
        Cmd::Gui { .. } => unreachable!(),
        Cmd::Help => {
            print_usage();
            ExitCode::SUCCESS
        }
        Cmd::Check => run_check(),
        Cmd::Install { .. } => run_install(),
        Cmd::Uninstall { .. } => run_uninstall(),
        Cmd::Enable { app } => run_toggle(true, app),
        Cmd::Disable { app } => run_toggle(false, app),
    }
}

fn print_usage() {
    println!("OffTab Setup — cài đặt, điều khiển và gỡ OffTab (không cần quyền Admin)");
    println!();
    println!("Cách dùng:");
    println!("  offtab-setup.exe                        Mở giao diện");
    println!("  offtab-setup.exe --install              Mở giao diện ở trang cài đặt");
    println!("  offtab-setup.exe --install --yes        Cài đặt không giao diện");
    println!("  offtab-setup.exe --uninstall            Mở giao diện xác nhận gỡ");
    println!("  offtab-setup.exe --uninstall --yes      Gỡ không giao diện");
    println!("  offtab-setup.exe --check                Kiểm tra môi trường Office");
    println!("  offtab-setup.exe --enable  [--app word|excel|powerpoint]   Bật OffTab");
    println!("  offtab-setup.exe --disable [--app word|excel|powerpoint]   Tắt OffTab");
    println!("  offtab-setup.exe --help                 Hiện trợ giúp này");
}

fn print_office_summary(env: &OfficeEnvironment) {
    println!("Môi trường Microsoft Office phát hiện được:");
    println!("  - Phiên bản : {}", env.version);
    println!("  - Kiến trúc : {}", env.bitness.label());
    if !env.apps_found.is_empty() {
        println!("  - Ứng dụng  :");
        for (name, path) in &env.apps_found {
            println!("      * {name}: {}", path.display());
        }
    }
}

fn run_check() -> ExitCode {
    match detect_office() {
        Ok(env) => {
            print_office_summary(&env);
            println!("\n[OK] Môi trường Office tương thích hoàn toàn với OffTab.");
            ExitCode::SUCCESS
        }
        Err(reason) => {
            eprintln!("[LOI] Không thể cài đặt OffTab:\n{reason}");
            ExitCode::FAILURE
        }
    }
}

fn run_install() -> ExitCode {
    let env = match detect_office() {
        Ok(e) => e,
        Err(reason) => {
            eprintln!("[LOI] Không thể cài đặt OffTab:\n{reason}");
            return ExitCode::FAILURE;
        }
    };
    print_office_summary(&env);
    let result = (|| -> Result<std::path::PathBuf, String> {
        let payload = payload::embedded();
        if !payload.is_complete() {
            return Err("bản build này thiếu payload".to_string());
        }
        let paths = Paths::real()?;
        let self_exe = std::env::current_exe().map_err(|e| format!("current_exe lỗi: {e}"))?;
        let office = machine::office_summary(&env);
        install::install(
            &Reg::real(),
            &paths,
            &payload,
            &self_exe,
            &office,
            &mut |s| {
                println!(
                    "{}",
                    match s {
                        Stage::Copying => "Đang chép file...",
                        Stage::Registering => "Đang đăng ký với Office...",
                        Stage::Shortcut => "Đang tạo lối tắt...",
                        Stage::Done => "Xong.",
                    }
                );
            },
        )?;
        Ok(paths.bin)
    })();
    match result {
        Ok(bin) => {
            println!("\n[THANH CONG] Đã cài đặt OffTab vào: {}", bin.display());
            println!("  - Hãy mở (hoặc khởi động lại) Word / Excel / PowerPoint để sử dụng.");
            ExitCode::SUCCESS
        }
        Err(err) => {
            eprintln!("\n[LOI] Cài đặt thất bại: {err}");
            ExitCode::FAILURE
        }
    }
}

fn run_uninstall() -> ExitCode {
    println!("Đang gỡ cài đặt OffTab...");
    let paths = match Paths::real() {
        Ok(p) => p,
        Err(e) => {
            eprintln!("[LOI] {e}");
            return ExitCode::FAILURE;
        }
    };
    let running = std::env::current_exe().unwrap_or_default();
    let left = install::uninstall(&Reg::real(), &paths, &running);
    for f in &left {
        eprintln!(
            "[CANH BAO] Chưa xoá được '{}' ngay; sẽ xoá sau khi thoát.",
            f.display()
        );
    }
    println!("[THANH CONG] Đã gỡ cài đặt OffTab khỏi Microsoft Office.");
    ExitCode::SUCCESS
}

fn run_toggle(on: bool, app: Option<OfficeApp>) -> ExitCode {
    let reg = Reg::real();
    let Some(bitness) = reg.installed_bitness() else {
        eprintln!("OffTab chưa được cài.");
        return ExitCode::FAILURE;
    };
    let paths = match Paths::real() {
        Ok(p) => p,
        Err(e) => {
            eprintln!("[LOI] {e}");
            return ExitCode::FAILURE;
        }
    };
    let result = match app {
        None => install::set_master(&reg, &paths, on, bitness),
        Some(a) => install::set_app(&reg, &paths, a, on, bitness),
    };
    match result {
        Ok(()) => {
            let what = app.map_or("OffTab", |a| a.label());
            println!("Đã {} {what}.", if on { "bật" } else { "tắt" });
            ExitCode::SUCCESS
        }
        Err(e) => {
            eprintln!("[LOI] {e}");
            ExitCode::FAILURE
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::registry::OfficeApp;

    fn p(a: &[&str]) -> Result<Cmd, String> {
        let v: Vec<String> = a.iter().map(|s| s.to_string()).collect();
        parse(&v)
    }

    #[test]
    fn parses_every_form() {
        assert_eq!(
            p(&[]),
            Ok(Cmd::Gui {
                start: GuiStart::Auto
            })
        );
        assert_eq!(
            p(&["--install"]),
            Ok(Cmd::Gui {
                start: GuiStart::Install
            })
        );
        assert_eq!(p(&["--install", "--yes"]), Ok(Cmd::Install { yes: true }));
        assert_eq!(p(&["--uninstall", "-y"]), Ok(Cmd::Uninstall { yes: true }));
        assert_eq!(
            p(&["--uninstall"]),
            Ok(Cmd::Gui {
                start: GuiStart::UninstallConfirm
            })
        );
        assert_eq!(
            p(&["--disable", "--app", "excel"]),
            Ok(Cmd::Disable {
                app: Some(OfficeApp::Excel)
            })
        );
        assert_eq!(p(&["--enable"]), Ok(Cmd::Enable { app: None }));
        assert_eq!(p(&["--check"]), Ok(Cmd::Check));
        assert_eq!(p(&["--help"]), Ok(Cmd::Help));
        assert!(p(&["--app", "word"]).is_err());
        assert!(p(&["--bogus"]).is_err());
        assert!(p(&["--enable", "--app", "visio"]).is_err());
    }
}
