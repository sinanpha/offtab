mod adopt;
mod app;
mod cloak;
mod frame;
mod ipc;
mod nonclient;
mod office_com;
mod paths;
mod preview;
mod render;
mod restore;
mod trace;
mod watch;
mod win;

use std::time::{Duration, Instant};

use offtab_core::app::AppKind;
use offtab_core::layout::{self, Rect};
use offtab_core::state::{self, PersistedState};
use windows::Win32::UI::HiDpi::{
    GetDpiForWindow, SetProcessDpiAwarenessContext, DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2,
};
use windows::Win32::UI::WindowsAndMessaging::{
    DispatchMessageW, GetMessageW, IsZoomed, KillTimer, SetTimer, ShowWindow, TranslateMessage,
    MSG, SW_MAXIMIZE, SW_MINIMIZE, SW_RESTORE, WM_TIMER,
};

use crate::app::App;
use crate::frame::{Frame, FrameMsg};

const USAGE: &str =
    "usage: offtab [--sandbox-only | --all | --from-addin | --restore-all | --demo[=word|excel|ppt]]";

fn main() {
    // SAFETY: plain process-wide setting, no pointers; must run before any window exists.
    // Failure (already set by manifest) is harmless, so the result is ignored.
    let _ = unsafe { SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2) };

    let args: Vec<String> = std::env::args().skip(1).collect();
    if matches!(args.as_slice(), [flag] if flag == "--from-addin") {
        // Acquire the single-instance mutex BEFORE loading state.json or running restore_orphans,
        // so a duplicate `--from-addin` spawn can never strip/restore windows managed by a live host.
        let host_mutex = match ipc::HostMutex::acquire() {
            Ok(Some(m)) => m,
            Ok(None) => return,
            Err(e) => {
                eprintln!("lỗi khóa mutex host ({e})");
                std::process::exit(1);
            }
        };
        let persisted = load_and_restore_orphans();
        if let Err(e) = run_host(false, true, persisted, Some(host_mutex)) {
            eprintln!("lỗi chạy host ({e})");
            std::process::exit(1);
        }
        return;
    }

    // Ruling R23: clean up any orphans from a prior crashed run and persist the cleared list
    // before handling CLI flags, so even a bare invocation cleans up stale records.
    let persisted = load_and_restore_orphans();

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
            if let Err(e) = run_host(true, false, persisted, None) {
                eprintln!("lỗi chạy host ({e})");
                std::process::exit(1);
            }
        }
        [flag] if flag == "--sandbox-only" => {
            if let Err(e) = run_host(true, false, persisted, None) {
                eprintln!("lỗi chạy host ({e})");
                std::process::exit(1);
            }
        }
        [flag] if flag == "--all" => {
            if let Err(e) = run_host(false, false, persisted, None) {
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

fn load_and_restore_orphans() -> PersistedState {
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
    persisted
}

fn run_host(
    sandbox_only: bool,
    from_addin: bool,
    persisted: PersistedState,
    _host_mutex: Option<ipc::HostMutex>,
) -> windows::core::Result<()> {
    let (ipc_tx, ipc_rx) = std::sync::mpsc::channel();
    let ipc_server = if from_addin {
        Some(ipc::IpcServer::start(ipc_tx)?)
    } else {
        None
    };

    let (tx, rx) = std::sync::mpsc::channel();
    let watch_handle = watch::install(tx)?;

    let mut app = App::new(sandbox_only, persisted);
    let adopted = app.adopt_existing()?;
    if !from_addin && adopted == 0 && !app.has_active_work() {
        if sandbox_only {
            println!("không tìm thấy cửa sổ Office hợp lệ nào trong sandbox");
        } else {
            println!("không tìm thấy cửa sổ Office hợp lệ nào đang mở");
        }
        return Ok(());
    }

    // In `--from-addin` mode, allow up to 15s for the launching add-in to connect on the pipe
    // so a stray invocation can never linger in the background (spec §4: 0 byte RAM).
    // The 1s timer also serves as the periodic safety net for `prune_closed_tabs()` so high-rate
    // UI messages (WM_MOUSEMOVE / WM_NCHITTEST / WM_PAINT) never scan Office windows.
    let startup_deadline = Instant::now() + Duration::from_secs(15);
    // SAFETY: thread-owned timer (hwnd = None) delivering WM_TIMER every 1s.
    let idle_timer_id = unsafe { SetTimer(None, 0, 1000, None) };
    // Fast re-check timer, alive only while `App::fast_poll_interval` asks for it.
    let mut fast_timer_id: usize = 0;
    let mut fast_interval: Option<u32> = None;

    let mut msg = MSG::default();
    // SAFETY: standard Win32 message loop for the host UI thread.
    while unsafe { GetMessageW(&mut msg, None, 0, 0) }.as_bool() {
        // Only the thread timers below (no window) are the host's own ticks; a window's timer
        // (the tab strip's hover-card delay) must reach that window's procedure.
        let is_timer = msg.message == WM_TIMER && msg.hwnd.0.is_null();
        if msg.message != watch::WM_APP_WATCH_WAKE
            && msg.message != ipc::WM_APP_IPC_WAKE
            && msg.message != office_com::WM_APP_COM_WAKE
            && !is_timer
        {
            unsafe {
                let _ = TranslateMessage(&msg);
                DispatchMessageW(&msg);
            }
        }
        watch::clear_wake_flag();
        for ev in rx.try_iter() {
            app.handle_watch_event(ev);
        }
        for ev in ipc_rx.try_iter() {
            app.handle_ipc_event(ev);
        }
        app.poll_resolved_paths();
        if is_timer {
            if msg.wParam.0 != fast_timer_id || fast_timer_id == 0 {
                app.prune_closed_tabs();
                app.check_strip_zorder();
            }
            app.poll_pending_bare();
        }
        app.poll_zfix();
        app.poll_reveal();
        let want = app.fast_poll_interval();
        if want != fast_interval {
            if fast_timer_id != 0 {
                let _ = unsafe { KillTimer(None, fast_timer_id) };
                fast_timer_id = 0;
            }
            if let Some(ms) = want {
                // SAFETY: thread-owned timer (hwnd = None), killed as soon as it is not needed.
                fast_timer_id = unsafe { SetTimer(None, 0, ms, None) };
            }
            fast_interval = want;
        }
        let still_active = app.poll_frames();
        if from_addin {
            let waiting_first_client =
                !app.ever_had_ipc_client() && Instant::now() < startup_deadline;
            if !still_active && !app.has_ipc_clients() && !waiting_first_client {
                break;
            }
        } else if !still_active {
            break;
        }
    }

    if idle_timer_id != 0 {
        let _ = unsafe { KillTimer(None, idle_timer_id) };
    }
    if fast_timer_id != 0 {
        let _ = unsafe { KillTimer(None, fast_timer_id) };
    }
    // Unhook before releasing windows on exit so release changes do not feed back into hooks.
    drop(watch_handle);
    // Release every adopted Office window cleanly before closing the pipe so add-in watchdogs
    // see healthy windows and do not trigger crash-recovery.
    app.release_all();
    restore::clear_taskbar_cache();
    drop(ipc_server);
    Ok(())
}

fn run_demo(app: AppKind) -> windows::core::Result<()> {
    let frame = Frame::create_with_mode(app, false)?;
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
                FrameMsg::MergeAll => {
                    detached.iter_mut().for_each(|d| *d = false);
                    frame.set_tabs_with_states(titles.clone(), detached.clone(), active);
                    frame.redraw();
                }
                FrameMsg::ReorderTab { from, to } => {
                    if from < titles.len() && to < titles.len() && from != to {
                        let t = titles.remove(from);
                        let d = detached.remove(from);
                        titles.insert(to, t);
                        detached.insert(to, d);
                        if let Some(a) = active {
                            active = Some(if a == from {
                                to
                            } else if from < a && a <= to {
                                a - 1
                            } else if to <= a && a < from {
                                a + 1
                            } else {
                                a
                            });
                        }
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
                FrameMsg::FinishTabDrag
                | FrameMsg::BeginTearOff { .. }
                | FrameMsg::EndTearOff { .. } => {}
            }
        }
        if should_exit {
            break;
        }
    }

    Ok(())
}
