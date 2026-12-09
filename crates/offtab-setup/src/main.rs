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
// API cài/gỡ/bật-tắt được GUI ở task sau dùng.
#[allow(dead_code)]
mod install;
// Được các màn hình GUI ở task sau dùng.
#[allow(dead_code)]
mod machine;
// Một phần API (OfficeApp, master switch, ...) được các màn hình GUI ở task sau dùng.
// Tạm thời Payload chưa nhúng.
#[allow(dead_code)]
mod payload;
// Một phần API (OfficeApp, master switch, ...) được các màn hình GUI ở task sau dùng.
#[allow(dead_code)]
mod registry;

use std::fs;
use std::io::{self, Write};
use std::path::{Path, PathBuf};
use std::process::ExitCode;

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

fn load_payload(bitness: Bitness) -> Result<payload::Payload, String> {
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

    let read = |p: &Path| -> Result<&'static [u8], String> {
        let bytes = fs::read(p).map_err(|e| format!("Không đọc được '{}': {e}", p.display()))?;
        // Tạm thời (tới khi nhúng payload): giữ bytes suốt đời tiến trình CLI.
        Ok(Box::leak(bytes.into_boxed_slice()))
    };
    let addin = read(&addin_src)?;
    Ok(payload::Payload {
        host: read(&host_src)?,
        addin_x64: if bitness == Bitness::X64 { addin } else { &[] },
        addin_x86: if bitness == Bitness::X86 { addin } else { &[] },
    })
}

fn run_install(env: &OfficeEnvironment) -> Result<PathBuf, String> {
    let payload = load_payload(env.bitness)?;
    let paths = install::Paths::real()?;
    let self_exe = std::env::current_exe().map_err(|e| format!("current_exe lỗi: {e}"))?;
    let office = machine::office_summary(env);
    install::install(
        &registry::Reg::real(),
        &paths,
        &payload,
        &self_exe,
        &office,
        &mut |_| {},
    )?;
    Ok(paths.bin)
}

fn run_uninstall() -> ExitCode {
    println!("Đang gỡ cài đặt OffTab...");
    let paths = match install::Paths::real() {
        Ok(p) => p,
        Err(e) => {
            eprintln!("[LOI] {e}");
            return ExitCode::FAILURE;
        }
    };
    let running = std::env::current_exe().unwrap_or_default();
    println!(
        "  Khôi phục cửa sổ Office, xoá Registry HKCU và file trong {}...",
        paths.bin.display()
    );
    let left = install::uninstall(&registry::Reg::real(), &paths, &running);
    for f in &left {
        eprintln!(
            "     [CANH BAO] Chưa xoá được '{}' ngay; sẽ xoá sau khi thoát.",
            f.display()
        );
    }
    println!("[THANH CONG] Đã gỡ cài đặt OffTab khỏi Microsoft Office.");
    ExitCode::SUCCESS
}
