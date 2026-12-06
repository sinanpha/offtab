mod paths;
mod restore;
mod win;

use offtab_core::state;
use windows::Win32::UI::HiDpi::{
    SetProcessDpiAwarenessContext, DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2,
};

const USAGE: &str = "usage: offtab --restore-all";

fn main() {
    // SAFETY: plain process-wide setting, no pointers; must run before any window exists.
    // Failure (already set by manifest) is harmless, so the result is ignored.
    let _ = unsafe { SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2) };

    // Ruling R23: clean up any orphans from a prior crashed run and persist the cleared list
    // before parsing CLI flags, so even a bare invocation cleans up stale records.
    let state_path = paths::state_file();
    let mut persisted = state::load(&state_path);
    let before_orphans = persisted.orphans.len();
    if before_orphans > 0 {
        let out = restore::restore_orphans(&mut persisted);
        if out.restored > 0 {
            println!("đã khôi phục {} cửa sổ orphan", out.restored);
        }
        if out.failed > 0 {
            eprintln!("{} cửa sổ orphan không khôi phục được", out.failed);
        }
        if persisted.orphans.len() != before_orphans {
            if let Err(e) = state::save(&state_path, &persisted) {
                eprintln!("không lưu được trạng thái sau khi dọn orphan ({e})");
            }
        }
    }

    let args: Vec<String> = std::env::args().skip(1).collect();
    match args.as_slice() {
        [flag] if flag == "--restore-all" => {
            let out = restore::restore_all();
            println!("đã khôi phục {} cửa sổ", out.restored);
            if out.failed > 0 {
                eprintln!("{} cửa sổ không khôi phục được", out.failed);
                std::process::exit(1);
            }
        }
        _ => {
            eprintln!("{USAGE}");
            std::process::exit(2);
        }
    }
}
