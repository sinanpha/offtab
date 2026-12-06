mod restore;
mod win;

use windows::Win32::UI::HiDpi::{
    SetProcessDpiAwarenessContext, DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2,
};

const USAGE: &str = "usage: offtab --restore-all";

fn main() {
    // SAFETY: plain process-wide setting, no pointers; must run before any window exists.
    // Failure (already set by manifest) is harmless, so the result is ignored.
    let _ = unsafe { SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2) };

    let args: Vec<String> = std::env::args().skip(1).collect();
    match args.as_slice() {
        [flag] if flag == "--restore-all" => {
            let n = restore::restore_all();
            println!("đã khôi phục {n} cửa sổ");
        }
        _ => {
            eprintln!("{USAGE}");
            std::process::exit(2);
        }
    }
}
