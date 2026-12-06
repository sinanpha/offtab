mod adopt;
mod app;
mod frame;
mod nonclient;
mod paths;
mod render;
mod restore;
mod watch;
mod win;

use offtab_core::app::AppKind;
use offtab_core::layout::{self, Rect};
use offtab_core::state::{self, PersistedState};
use windows::Win32::UI::HiDpi::{
    GetDpiForWindow, SetProcessDpiAwarenessContext, DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2,
};
use windows::Win32::UI::WindowsAndMessaging::{
    DispatchMessageW, GetMessageW, IsZoomed, ShowWindow, TranslateMessage, MSG, SW_MAXIMIZE,
    SW_MINIMIZE, SW_RESTORE,
};

use crate::app::App;
use crate::frame::{Frame, FrameMsg};

const USAGE: &str = "usage: offtab [--sandbox-only | --restore-all | --demo[=word|excel|ppt]]";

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
        [flag] if flag == "--demo" => {
            if let Err(e) = run_demo(AppKind::Word) {
                eprintln!("lỗi chạy --demo ({e})");
                std::process::exit(1);
            }
        }
        [flag] if flag == "--demo=word" => {
            if let Err(e) = run_demo(AppKind::Word) {
                eprintln!("lỗi chạy --demo ({e})");
                std::process::exit(1);
            }
        }
        [flag] if flag == "--demo=excel" => {
            if let Err(e) = run_demo(AppKind::Excel) {
                eprintln!("lỗi chạy --demo ({e})");
                std::process::exit(1);
            }
        }
        [flag] if flag == "--demo=ppt" => {
            if let Err(e) = run_demo(AppKind::PowerPoint) {
                eprintln!("lỗi chạy --demo ({e})");
                std::process::exit(1);
            }
        }
        [] => {
            if let Err(e) = run_host(true, persisted) {
                eprintln!("lỗi chạy host ({e})");
                std::process::exit(1);
            }
        }
        [flag] if flag == "--sandbox-only" => {
            if let Err(e) = run_host(true, persisted) {
                eprintln!("lỗi chạy host ({e})");
                std::process::exit(1);
            }
        }
        _ => {
            eprintln!("{USAGE}");
            std::process::exit(2);
        }
    }
}

fn run_host(sandbox_only: bool, persisted: PersistedState) -> windows::core::Result<()> {
    let (tx, rx) = std::sync::mpsc::channel();
    let watch_handle = watch::install(tx)?;

    let mut app = App::new(sandbox_only, persisted);
    let adopted = app.adopt_existing()?;
    if adopted == 0 && !app.has_active_work() {
        println!("không tìm thấy cửa sổ Office hợp lệ nào trong sandbox");
        return Ok(());
    }

    let mut msg = MSG::default();
    // SAFETY: standard Win32 message loop for the host UI thread.
    while unsafe { GetMessageW(&mut msg, None, 0, 0) }.as_bool() {
        if msg.message != watch::WM_APP_WATCH_WAKE {
            unsafe {
                let _ = TranslateMessage(&msg);
                DispatchMessageW(&msg);
            }
        }
        watch::clear_wake_flag();
        for ev in rx.try_iter() {
            app.handle_watch_event(ev);
        }
        if !app.poll_frames() {
            break;
        }
    }

    // Unhook before releasing windows on exit so release changes do not feed back into hooks.
    drop(watch_handle);
    // Release every adopted Office window cleanly before exiting so none are left headless.
    app.release_all();
    Ok(())
}

fn run_demo(app: AppKind) -> windows::core::Result<()> {
    let frame = Frame::create(app)?;
    let dpi = {
        // SAFETY: read-only DPI query on the live demo frame.
        let d = unsafe { GetDpiForWindow(frame.hwnd()) };
        if d == 0 {
            96
        } else {
            d
        }
    };

    let (ext, mut titles) = match app {
        AppKind::Word => (
            "docx",
            vec![
                "Bao cao.docx".to_string(),
                "Hop dong.docx".to_string(),
                "Phu luc.docx".to_string(),
            ],
        ),
        AppKind::Excel => (
            "xlsx",
            vec![
                "DoanhThu.xlsx".to_string(),
                "KPI.xlsx".to_string(),
                "KeHoach.xlsx".to_string(),
            ],
        ),
        AppKind::PowerPoint => (
            "pptx",
            vec![
                "GioiThieu.pptx".to_string(),
                "BaoCaoQuy.pptx".to_string(),
                "TongKet.pptx".to_string(),
            ],
        ),
    };
    let mut detached = vec![false; titles.len()];
    let mut active: Option<usize> = Some(0);
    let mut next_doc = 1usize;

    let w = layout::scale(900, dpi);
    let h = layout::scale(220, dpi);
    frame.set_geometry(Rect {
        left: 160,
        top: 120,
        right: 160 + w,
        bottom: 120 + h,
    });
    frame.set_tabs_with_states(titles.clone(), detached.clone(), active);
    frame.show();

    let mut msg = MSG::default();
    // SAFETY: standard Win32 message loop for the current UI thread.
    while unsafe { GetMessageW(&mut msg, None, 0, 0) }.as_bool() {
        unsafe {
            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }

        let mut should_exit = false;
        for fmsg in frame.drain_msgs() {
            println!("{fmsg:?}");
            match fmsg {
                FrameMsg::SelectTab(i) => {
                    if i < titles.len() && !detached[i] {
                        active = Some(i);
                        frame.set_tabs_with_states(titles.clone(), detached.clone(), active);
                        frame.redraw();
                    }
                }
                FrameMsg::CloseTab(i) => {
                    if i < titles.len() {
                        titles.remove(i);
                        detached.remove(i);
                        active = detached.iter().position(|&d| !d);
                        frame.set_tabs_with_states(titles.clone(), detached.clone(), active);
                        frame.redraw();
                    }
                }
                FrameMsg::NewTab => {
                    titles.push(format!("Tai lieu {next_doc}.{ext}"));
                    detached.push(false);
                    next_doc += 1;
                    active = Some(titles.len() - 1);
                    frame.set_tabs_with_states(titles.clone(), detached.clone(), active);
                    frame.redraw();
                }
                FrameMsg::Detach(i) => {
                    if i < detached.len() {
                        detached[i] = true;
                        if active == Some(i) {
                            active = detached.iter().position(|&d| !d);
                        }
                        frame.set_tabs_with_states(titles.clone(), detached.clone(), active);
                        frame.redraw();
                    }
                }
                FrameMsg::Reattach(i) => {
                    if i < detached.len() {
                        detached[i] = false;
                        active = Some(i);
                        frame.set_tabs_with_states(titles.clone(), detached.clone(), active);
                        frame.redraw();
                    }
                }
                FrameMsg::Minimize => {
                    // SAFETY: live demo window handle.
                    let _ = unsafe { ShowWindow(frame.hwnd(), SW_MINIMIZE) };
                }
                FrameMsg::ToggleMaximize => {
                    // SAFETY: live demo window handle.
                    let cmd = if unsafe { IsZoomed(frame.hwnd()).as_bool() } {
                        SW_RESTORE
                    } else {
                        SW_MAXIMIZE
                    };
                    let _ = unsafe { ShowWindow(frame.hwnd(), cmd) };
                }
                FrameMsg::CloseGroup => {
                    should_exit = true;
                }
            }
        }
        if should_exit {
            break;
        }
    }

    Ok(())
}
