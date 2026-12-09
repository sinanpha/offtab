//! Trình cài đặt, bảng điều khiển và gỡ cài đặt OffTab (`offtab-setup.exe`).
//!
//! Cài đặt 100% dưới `%LOCALAPPDATA%\OffTab\bin\` và `HKCU` (không cần quyền Admin).
//! Chạy `--help` để xem các tham số dòng lệnh.
#![windows_subsystem = "windows"]

mod cli;
mod detect;
mod install;
// Trạng thái máy / chọn trang: chỉ giao diện (task sau) dùng.
#[allow(dead_code)]
mod machine;
mod payload;
mod registry;
mod ui;

fn main() -> std::process::ExitCode {
    cli::main_entry()
}
