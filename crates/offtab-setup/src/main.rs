//! Trình cài đặt và gỡ cài đặt OffTab (`offtab-setup.exe`).
//!
//! Cài đặt 100% dưới `%LOCALAPPDATA%\OffTab\bin\` và `HKCU` (không cần quyền Admin).
//!
//! Cách dùng:
//!   offtab-setup.exe               Cài đặt OffTab (hỏi xác nhận tương tác)
//!   offtab-setup.exe --install     Cài đặt OffTab (thêm --yes để bỏ qua bước hỏi)
//!   offtab-setup.exe --check       Chỉ kiểm tra môi trường Office, không thay đổi máy
//!   offtab-setup.exe --uninstall   Khôi phục mọi cửa sổ Office (--restore-all), xoá HKCU và file

mod detect;
// Được các màn hình GUI ở task sau dùng.
#[allow(dead_code)]
mod machine;
// Một phần API (OfficeApp, master switch, ...) được các màn hình GUI ở task sau dùng.
#[allow(dead_code)]
mod registry;

use std::fs;
use std::io::{self, Write};
use std::path::{Path, PathBuf};
use std::process::{Command, ExitCode};

use detect::{detect_office, Bitness, OfficeEnvironment};

fn main() -> ExitCode {
    unsafe {
        let _ = windows::Win32::System::Console::SetConsoleOutputCP(65001);
    }

    let args: Vec<String> = std::env::args().skip(1).collect();
    if args.iter().any(|a| a == "-h" || a == "--help") {
        print_usage();
        return ExitCode::SUCCESS;
    }

    let check_only = args.iter().any(|a| a == "--check");
    let uninstall = args.iter().any(|a| a == "--uninstall");
    let assume_yes = args.iter().any(|a| a == "--yes" || a == "-y");

    if uninstall {
        return run_uninstall();
    }

    println!("============================================================");
    println!("  OffTab — Thanh tab kieu Chrome cho Microsoft Office");
    println!("============================================================\n");

    let env = match detect_office() {
        Ok(e) => e,
        Err(reason) => {
            eprintln!("[LOI] Không thể cài đặt OffTab:\n{reason}");
            pause_if_interactive(assume_yes || check_only);
            return ExitCode::FAILURE;
        }
    };

    print_office_summary(&env);

    if check_only {
        println!("\n[OK] Môi trường Office tương thích hoàn toàn với OffTab.");
        return ExitCode::SUCCESS;
    }

    print_smartscreen_notice();

    if !assume_yes && !confirm_install() {
        println!("Đã huỷ cài đặt. Không có thay đổi nào được thực hiện.");
        return ExitCode::SUCCESS;
    }

    match run_install(&env) {
        Ok(bin_dir) => {
            println!(
                "\n[THANH CONG] Đã cài đặt OffTab vào: {}",
                bin_dir.display()
            );
            println!(
                "  - Hãy mở (hoặc khởi động lại) Microsoft Word / Excel / PowerPoint để sử dụng."
            );
            println!(
                "  - Khi cần khôi phục khẩn cấp cửa sổ Office: \"{}\\offtab.exe\" --restore-all",
                bin_dir.display()
            );
            println!(
                "  - Khi cần gỡ cài đặt: \"{}\\offtab-setup.exe\" --uninstall",
                bin_dir.display()
            );
            pause_if_interactive(assume_yes);
            ExitCode::SUCCESS
        }
        Err(err) => {
            eprintln!("\n[LOI] Cài đặt thất bại: {err}");
            pause_if_interactive(assume_yes);
            ExitCode::FAILURE
        }
    }
}

fn print_usage() {
    println!("OffTab Setup — Trình cài đặt / gỡ cài đặt OffTab (không cần quyền Admin)");
    println!();
    println!("Cách dùng:");
    println!("  offtab-setup.exe                  Cài đặt OffTab (tự dò Office x64/x86)");
    println!("  offtab-setup.exe --install --yes  Cài đặt tự động không hỏi xác nhận");
    println!("  offtab-setup.exe --check          Chỉ kiểm tra tương thích Office");
    println!("  offtab-setup.exe --uninstall      Khôi phục cửa sổ Office và gỡ cài đặt hoàn toàn");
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

fn print_smartscreen_notice() {
    println!();
    println!("------------------------------------------------------------");
    println!("LƯU Ý QUAN TRỌNG VỀ BẢO MẬT (SmartScreen & Trust Center):");
    println!("  OffTab phiên bản 1 chưa ký số Authenticode.");
    println!("  1. Nếu Windows SmartScreen hiện hộp thoại 'Windows protected your PC':");
    println!("     Bấm 'More info' (Thông tin thêm) -> 'Run anyway' (Vẫn chạy).");
    println!("  2. Nếu Microsoft Office hiện cảnh báo Trust Center cho add-in:");
    println!("     Chọn cho phép nạp add-in OffTab (hoặc kiểm tra File -> Options");
    println!("     -> Trust Center -> Trust Center Settings -> Add-ins).");
    println!("  3. OffTab KHÔNG tạo dịch vụ nền, KHÔNG tự khởi động cùng Windows.");
    println!("     Khi đóng hết Office, OffTab thoát hoàn toàn (0 byte RAM).");
    println!("------------------------------------------------------------");
}

fn confirm_install() -> bool {
    print!("\nBạn có muốn tiếp tục cài đặt OffTab không? [Y/n]: ");
    let _ = io::stdout().flush();
    let mut input = String::new();
    if io::stdin().read_line(&mut input).is_err() {
        return false;
    }
    let trimmed = input.trim().to_ascii_lowercase();
    trimmed.is_empty() || trimmed == "y" || trimmed == "yes" || trimmed == "c" || trimmed == "co"
}

fn pause_if_interactive(skip: bool) {
    if skip {
        return;
    }
    print!("\nNhấn Enter để đóng cửa sổ...");
    let _ = io::stdout().flush();
    let mut dummy = String::new();
    let _ = io::stdin().read_line(&mut dummy);
}

fn install_bin_dir() -> Result<PathBuf, String> {
    let local = std::env::var_os("LOCALAPPDATA")
        .ok_or_else(|| "Không tìm thấy biến môi trường LOCALAPPDATA.".to_string())?;
    Ok(PathBuf::from(local).join("OffTab").join("bin"))
}

fn resolve_payloads(bitness: Bitness) -> Result<(PathBuf, PathBuf), String> {
    let exe_path = std::env::current_exe().map_err(|e| format!("current_exe lỗi: {e}"))?;
    let exe_dir = exe_path
        .parent()
        .ok_or_else(|| "Không xác định được thư mục chứa offtab-setup.exe.".to_string())?;

    let host_src = exe_dir.join("offtab.exe");
    if !host_src.is_file() {
        return Err(format!(
            "Không tìm thấy '{}' nằm cùng thư mục với offtab-setup.exe.",
            host_src.display()
        ));
    }

    let addin_named = exe_dir.join(bitness.addin_bundle_filename());
    let addin_plain = exe_dir.join("offtab_addin.dll");
    let addin_src = if addin_named.is_file() {
        addin_named
    } else if addin_plain.is_file() {
        addin_plain
    } else {
        return Err(format!(
            "Không tìm thấy '{}' hoặc '{}' nằm cùng thư mục với offtab-setup.exe.",
            addin_named.display(),
            addin_plain.display()
        ));
    };

    Ok((host_src, addin_src))
}

fn run_install(env: &OfficeEnvironment) -> Result<PathBuf, String> {
    let (host_src, addin_src) = resolve_payloads(env.bitness)?;
    let bin_dir = install_bin_dir()?;
    fs::create_dir_all(&bin_dir)
        .map_err(|e| format!("Không tạo được thư mục '{}': {e}", bin_dir.display()))?;

    let host_dst = bin_dir.join("offtab.exe");
    let addin_dst = bin_dir.join("offtab_addin.dll");
    let setup_dst = bin_dir.join("offtab-setup.exe");

    copy_if_different(&host_src, &host_dst)?;
    copy_if_different(&addin_src, &addin_dst)?;
    if let Ok(cur_exe) = std::env::current_exe() {
        let _ = copy_if_different(&cur_exe, &setup_dst);
    }

    let size_kb = [&host_dst, &addin_dst, &setup_dst]
        .iter()
        .filter_map(|p| fs::metadata(p).ok())
        .map(|m| m.len())
        .sum::<u64>()
        .div_ceil(1024) as u32;
    registry::Reg::real().register(env.bitness, &addin_dst, &setup_dst, [true; 3], size_kb)?;
    Ok(bin_dir)
}

fn copy_if_different(src: &Path, dst: &Path) -> Result<(), String> {
    if src == dst {
        return Ok(());
    }
    let mut last_err = None;
    for attempt in 0..8 {
        match fs::copy(src, dst) {
            Ok(_) => return Ok(()),
            Err(e) => {
                let locked =
                    e.raw_os_error() == Some(32) || e.kind() == io::ErrorKind::PermissionDenied;
                last_err = Some(e);
                if !locked || attempt == 7 {
                    break;
                }
                std::thread::sleep(std::time::Duration::from_millis(400));
            }
        }
    }
    let err = last_err.unwrap();
    Err(format!(
        "Không thể sao chép '{}' -> '{}' (hãy đóng hết Word/Excel/PowerPoint hoặc kết thúc tiến trình offtab.exe nếu đang chạy): {err}",
        src.display(),
        dst.display()
    ))
}

fn run_uninstall() -> ExitCode {
    println!("Đang gỡ cài đặt OffTab...");

    // Bước 1 (BẮT BUỘC theo thiết kế §10): khôi phục mọi cửa sổ Office trước khi xoá file.
    if let Ok(bin_dir) = install_bin_dir() {
        let host_exe = bin_dir.join("offtab.exe");
        if host_exe.is_file() {
            println!("  1. Chạy offtab.exe --restore-all để khôi phục mọi cửa sổ Office...");
            let _ = Command::new(&host_exe).arg("--restore-all").status();
        }
    }

    // Bước 2: xoá toàn bộ khoá HKCU ở cả 64-bit và 32-bit view.
    println!("  2. Xoá các khoá Registry HKCU của OffTab...");
    registry::Reg::real().unregister();

    // Bước 3: xoá file nhị phân, state.json và thư mục nếu rỗng.
    if let Ok(bin_dir) = install_bin_dir() {
        println!("  3. Dọn dẹp thư mục {}...", bin_dir.display());
        let cur_exe = std::env::current_exe().ok();
        for name in ["offtab.exe", "offtab_addin.dll", "offtab-setup.exe"] {
            let p = bin_dir.join(name);
            if name == "offtab-setup.exe" && cur_exe.as_deref() == Some(p.as_path()) {
                continue;
            }
            if p.is_file() {
                if let Err(e) = fs::remove_file(&p) {
                    eprintln!(
                        "     [CANH BAO] Không xoá được '{}' (có thể Office đang mở): {e}",
                        p.display()
                    );
                }
            }
        }
        let _ = fs::remove_dir(&bin_dir);
        if let Some(root_dir) = bin_dir.parent() {
            for state_name in ["state.json", "state.json.tmp"] {
                let sp = root_dir.join(state_name);
                if sp.is_file() {
                    let _ = fs::remove_file(&sp);
                }
            }
            let _ = fs::remove_dir(root_dir);
        }
    }

    println!("[THANH CONG] Đã gỡ cài đặt OffTab khỏi Microsoft Office.");
    ExitCode::SUCCESS
}
