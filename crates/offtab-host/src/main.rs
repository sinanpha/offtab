mod adopt;
mod frame;
mod paths;
mod render;
mod restore;
mod win;

use std::collections::BTreeMap;
use std::ffi::c_void;

use offtab_core::app::AppKind;
use offtab_core::filter;
use offtab_core::layout::{self, Rect, STRIP_HEIGHT_DIP};
use offtab_core::model::Model;
use offtab_core::state::{self, PersistedState};
use windows::Win32::Foundation::HWND;
use windows::Win32::UI::HiDpi::{
    GetDpiForWindow, SetProcessDpiAwarenessContext, DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2,
};
use windows::Win32::UI::WindowsAndMessaging::{
    DispatchMessageW, GetMessageW, IsZoomed, ShowWindow, TranslateMessage, MSG, SW_MAXIMIZE,
    SW_MINIMIZE, SW_RESTORE,
};

use crate::frame::{Frame, FrameMsg};

const USAGE: &str = "usage: offtab [--sandbox-only | --restore-all | --demo]";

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
            if let Err(e) = run_demo() {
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

fn run_host(sandbox_only: bool, mut persisted: PersistedState) -> windows::core::Result<()> {
    let candidates = win::discover::office_windows()?;
    let monitors = win::discover::display_monitors();
    let sandbox_dir = paths::sandbox_dir().to_string_lossy().into_owned();
    let sandbox_files = paths::sandbox_files();

    let mut by_app: BTreeMap<AppKind, Vec<(HWND, Option<String>)>> = BTreeMap::new();
    for (hwnd, app, title) in candidates {
        let facts = win::discover::window_facts(hwnd);
        if !filter::is_document_window(&facts) {
            continue;
        }
        let matched_path = if sandbox_only {
            let Some(path) = filter::match_sandbox_path(&title, app, &sandbox_files, &sandbox_dir)
            else {
                continue;
            };
            Some(path)
        } else {
            None
        };
        by_app.entry(app).or_default().push((hwnd, matched_path));
    }

    if by_app.is_empty() {
        println!("không tìm thấy cửa sổ Office hợp lệ nào trong sandbox");
        return Ok(());
    }

    let mut model = Model::new();
    let mut frames: BTreeMap<AppKind, Frame> = BTreeMap::new();

    for (app, windows) in by_app {
        let frame = Frame::create(app)?;
        let dpi = {
            // SAFETY: read-only DPI query on the live frame.
            let d = unsafe { GetDpiForWindow(frame.hwnd()) };
            if d == 0 {
                96
            } else {
                d
            }
        };

        let raw_rect = persisted
            .groups
            .get(&app)
            .map(|g| g.rect)
            .unwrap_or_else(|| win::window::get_restore_rect(windows[0].0));
        let mut group_rect = layout::clamp_to_monitors(raw_rect, &monitors);
        let min_w = layout::scale(480, dpi);
        let min_h = layout::scale(STRIP_HEIGHT_DIP + 240, dpi);
        if group_rect.width() < min_w {
            group_rect.right = group_rect.left + min_w;
        }
        if group_rect.height() < min_h {
            group_rect.bottom = group_rect.top + min_h;
        }
        group_rect = layout::clamp_to_monitors(group_rect, &monitors);
        frame.set_geometry(group_rect);

        let mut adopted_any = false;
        for (hwnd, matched_path) in windows {
            match adopt::adopt(hwnd, app, group_rect, dpi, &mut persisted) {
                Ok(mut tab) => {
                    tab.path = matched_path;
                    model.add(app, tab);
                    adopted_any = true;
                }
                Err(e) => {
                    eprintln!("không nhận được cửa sổ HWND 0x{:X} ({e})", hwnd.0 as isize);
                }
            }
        }

        if adopted_any {
            if let Some(group) = model.group(app) {
                let active_idx = group.active;
                let active_hwnd = active_idx
                    .and_then(|i| group.tabs.get(i))
                    .map(|t| HWND(t.hwnd as *mut c_void));
                for (i, tab) in group.tabs.iter().enumerate() {
                    if Some(i) != active_idx {
                        win::window::hide_window(HWND(tab.hwnd as *mut c_void));
                    }
                }
                frame.set_tabs(model.display_titles(app), active_idx);
                frame.show();
                frame.set_active_doc(active_hwnd);
            }
            frames.insert(app, frame);
        }
    }

    if frames.is_empty() {
        return Ok(());
    }

    let mut msg = MSG::default();
    // SAFETY: standard Win32 message loop for the host UI thread.
    while unsafe { GetMessageW(&mut msg, None, 0, 0) }.as_bool() {
        unsafe {
            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }

        let mut should_exit = false;
        for frame in frames.values() {
            for fmsg in frame.drain_msgs() {
                match fmsg {
                    FrameMsg::Minimize => {
                        let _ = unsafe { ShowWindow(frame.hwnd(), SW_MINIMIZE) };
                    }
                    FrameMsg::ToggleMaximize => {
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
                    FrameMsg::SelectTab(_) | FrameMsg::CloseTab(_) | FrameMsg::NewTab => {}
                }
            }
        }
        if should_exit {
            break;
        }
    }

    // Release every adopted Office window cleanly before exiting so none are left headless.
    for app in model.apps() {
        if let Some(group) = model.group(app) {
            for tab in &group.tabs {
                adopt::release(tab, &mut persisted);
            }
        }
    }

    Ok(())
}

fn run_demo() -> windows::core::Result<()> {
    let frame = Frame::create(AppKind::Word)?;
    let dpi = {
        // SAFETY: read-only DPI query on the live demo frame.
        let d = unsafe { GetDpiForWindow(frame.hwnd()) };
        if d == 0 {
            96
        } else {
            d
        }
    };

    let mut titles = vec![
        "Bao cao.docx".to_string(),
        "Hop dong.docx".to_string(),
        "Phu luc.docx".to_string(),
    ];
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
    frame.set_tabs(titles.clone(), active);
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
                    if i < titles.len() {
                        active = Some(i);
                        frame.set_tabs(titles.clone(), active);
                        frame.redraw();
                    }
                }
                FrameMsg::CloseTab(i) => {
                    if i < titles.len() {
                        titles.remove(i);
                        active = if titles.is_empty() {
                            None
                        } else {
                            let cur = active.unwrap_or(0);
                            if cur >= titles.len() {
                                Some(titles.len() - 1)
                            } else if i < cur {
                                Some(cur - 1)
                            } else {
                                Some(cur)
                            }
                        };
                        frame.set_tabs(titles.clone(), active);
                        frame.redraw();
                    }
                }
                FrameMsg::NewTab => {
                    titles.push(format!("Tai lieu {next_doc}.docx"));
                    next_doc += 1;
                    active = Some(titles.len() - 1);
                    frame.set_tabs(titles.clone(), active);
                    frame.redraw();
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
