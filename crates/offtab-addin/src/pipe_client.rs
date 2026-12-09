//! Client Named Pipe chạy trên luồng nền của add-in:
//! - Tự khởi chạy `offtab.exe --from-addin` nếu host chưa chạy.
//! - Gửi `Hello` + danh sách cửa sổ tài liệu qua `\\.\pipe\offtab`.
//! - Theo dõi pipe bằng `PeekNamedPipe`; nếu host chết bất thường khi add-in
//!   chưa tắt, kích hoạt Lưới an toàn lớp 1 (`restore_current_process_windows`).

use std::ffi::OsStr;
use std::io::{self, Read, Write};
use std::os::windows::ffi::OsStrExt;
use std::path::{Path, PathBuf};
use std::sync::mpsc::{self, RecvTimeoutError, Sender};
use std::thread::{self, JoinHandle};
use std::time::Duration;

use offtab_core::app::AppKind;
use offtab_core::ipc::{read_frame, session_pipe_name, write_frame, ClientMsg, HostMsg, PIPE_NAME};
use windows::core::{PCWSTR, PWSTR};
use windows::Win32::Foundation::{
    CloseHandle, GetLastError, ERROR_FILE_NOT_FOUND, ERROR_PIPE_BUSY, GENERIC_READ, GENERIC_WRITE,
    HANDLE, INVALID_HANDLE_VALUE,
};
use windows::Win32::Storage::FileSystem::{
    CreateFileW, ReadFile, WriteFile, FILE_FLAGS_AND_ATTRIBUTES, FILE_SHARE_NONE, OPEN_EXISTING,
};
use windows::Win32::System::Pipes::{PeekNamedPipe, WaitNamedPipeW};
use windows::Win32::System::RemoteDesktop::ProcessIdToSessionId;
use windows::Win32::System::Threading::{
    CreateProcessW, GetCurrentProcessId, CREATE_NO_WINDOW, PROCESS_INFORMATION, STARTUPINFOW,
};

use crate::office::{restore_current_process_windows, DwmChrome, OfficeWindowInfo};

enum WorkerCmd {
    Send(ClientMsg),
    Shutdown,
}

/// Queues messages for the pipe worker from any thread (e.g. Office's UI thread).
#[derive(Clone)]
pub(crate) struct ClientSender(Sender<WorkerCmd>);

impl ClientSender {
    /// `false` when the worker is gone (host never answered or already died).
    pub(crate) fn send(&self, msg: ClientMsg) -> bool {
        self.0.send(WorkerCmd::Send(msg)).is_ok()
    }
}

pub struct AddinClient {
    app: AppKind,
    pid: u32,
    tx: Option<Sender<WorkerCmd>>,
    handle: Option<JoinHandle<()>>,
    sink: Option<crate::sink::CloakSink>,
}

fn current_session_pipe_name() -> String {
    let mut session_id = 0u32;
    let ok = unsafe { ProcessIdToSessionId(GetCurrentProcessId(), &mut session_id) }.is_ok();
    if ok {
        session_pipe_name(session_id)
    } else {
        PIPE_NAME.to_string()
    }
}

impl AddinClient {
    /// Khởi chạy luồng nền nối tới pipe theo phiên Windows (tự bật `offtab.exe --from-addin` nếu cần).
    pub fn start(
        app: AppKind,
        host_exe: Option<PathBuf>,
        initial_windows: Vec<OfficeWindowInfo>,
    ) -> Self {
        // Sink first, so it already exists when the host starts switching tabs.
        let sink = crate::sink::CloakSink::start(app);
        let mut client =
            Self::start_with_pipe(app, current_session_pipe_name(), host_exe, initial_windows);
        client.sink = sink;
        client
    }

    pub(crate) fn start_with_pipe(
        app: AppKind,
        pipe_name: String,
        host_exe: Option<PathBuf>,
        initial_windows: Vec<OfficeWindowInfo>,
    ) -> Self {
        let pid = unsafe { GetCurrentProcessId() };
        let (tx, rx) = mpsc::channel::<WorkerCmd>();
        let handle = thread::spawn(move || {
            run_worker(
                app,
                pid,
                &pipe_name,
                host_exe.as_deref(),
                initial_windows,
                rx,
            );
        });
        Self {
            app,
            pid,
            tx: Some(tx),
            handle: Some(handle),
            sink: None,
        }
    }

    pub(crate) fn sender(&self) -> Option<ClientSender> {
        self.tx.clone().map(ClientSender)
    }

    pub fn send_windows(&self, windows: Vec<OfficeWindowInfo>) {
        let Some(tx) = &self.tx else { return };
        for w in windows {
            let _ = tx.send(WorkerCmd::Send(ClientMsg::WindowOpened {
                app: self.app,
                pid: self.pid,
                hwnd: w.hwnd,
                title: w.title,
                path: w.path,
            }));
        }
    }

    pub fn shutdown(&mut self) {
        if let Some(tx) = self.tx.take() {
            let _ = tx.send(WorkerCmd::Shutdown);
        }
        if let Some(handle) = self.handle.take() {
            let _ = handle.join();
        }
        // Stopping the sink uncloaks every window this process cloaked.
        if let Some(mut sink) = self.sink.take() {
            sink.shutdown();
        }
    }
}

impl Drop for AddinClient {
    fn drop(&mut self) {
        self.shutdown();
    }
}

fn run_worker(
    app: AppKind,
    pid: u32,
    pipe_name: &str,
    host_exe: Option<&Path>,
    initial_windows: Vec<OfficeWindowInfo>,
    rx: mpsc::Receiver<WorkerCmd>,
) {
    let mut pipe = match connect_or_spawn(pipe_name, host_exe) {
        Some(p) => p,
        None => return,
    };

    // Đọc Welcome đầu tiên từ host (host luôn gửi Welcome ngay sau ConnectNamedPipe).
    match read_frame::<_, HostMsg>(&mut pipe) {
        Ok(HostMsg::Welcome { host_pid }) => crate::sink::set_host_pid(host_pid),
        Ok(_) => {}
        Err(_) => return,
    }

    if write_frame(&mut pipe, &ClientMsg::Hello { app, pid }).is_err() {
        return;
    }

    for w in initial_windows {
        if write_frame(
            &mut pipe,
            &ClientMsg::WindowOpened {
                app,
                pid,
                hwnd: w.hwnd,
                title: w.title,
                path: w.path,
            },
        )
        .is_err()
        {
            restore_current_process_windows(app);
            return;
        }
    }

    let mut dwm_chrome = DwmChrome::new(app);
    dwm_chrome.sync();

    let mut idle_ticks: u64 = 0;
    loop {
        match rx.recv_timeout(Duration::from_millis(500)) {
            Ok(WorkerCmd::Send(msg)) => {
                if write_frame(&mut pipe, &msg).is_err() {
                    restore_current_process_windows(app);
                    return;
                }
                dwm_chrome.sync();
            }
            Ok(WorkerCmd::Shutdown) | Err(RecvTimeoutError::Disconnected) => {
                let _ = write_frame(&mut pipe, &ClientMsg::Bye { pid });
                return;
            }
            Err(RecvTimeoutError::Timeout) => {
                if !pipe.is_alive() {
                    // Host đã chết bất thường → Lưới an toàn lớp 1.
                    restore_current_process_windows(app);
                    return;
                }
                idle_ticks = idle_ticks.saturating_add(1);
                // Sync every 500ms during the first 4s startup window, then every 1000ms steady-state.
                if idle_ticks <= 8 || idle_ticks.is_multiple_of(2) {
                    dwm_chrome.sync();
                }
            }
        }
    }
}

fn connect_or_spawn(pipe_name: &str, host_exe: Option<&Path>) -> Option<PipeClientStream> {
    if let Some(stream) = try_connect(pipe_name) {
        return Some(stream);
    }

    if let Some(exe) = host_exe {
        if exe.is_file() {
            let _ = spawn_host(exe);
        }
    }

    for _ in 0..30 {
        if let Some(stream) = try_connect(pipe_name) {
            return Some(stream);
        }
        thread::sleep(Duration::from_millis(100));
    }
    None
}

fn try_connect(pipe_name: &str) -> Option<PipeClientStream> {
    let wide = to_wide(pipe_name);
    for _ in 0..3 {
        let handle = unsafe {
            CreateFileW(
                PCWSTR(wide.as_ptr()),
                GENERIC_READ.0 | GENERIC_WRITE.0,
                FILE_SHARE_NONE,
                None,
                OPEN_EXISTING,
                FILE_FLAGS_AND_ATTRIBUTES(0),
                None,
            )
        };
        match handle {
            Ok(h) if !h.is_invalid() && h != INVALID_HANDLE_VALUE => {
                return Some(PipeClientStream(h));
            }
            _ => {
                let err = unsafe { GetLastError() };
                if err == ERROR_PIPE_BUSY {
                    unsafe {
                        let _ = WaitNamedPipeW(PCWSTR(wide.as_ptr()), 500);
                    }
                    continue;
                }
                if err == ERROR_FILE_NOT_FOUND {
                    return None;
                }
                return None;
            }
        }
    }
    None
}

fn spawn_host(exe: &Path) -> bool {
    let cmd = format!("\"{}\" --from-addin", exe.display());
    let mut cmd_wide = to_wide(&cmd);
    let si = STARTUPINFOW {
        cb: std::mem::size_of::<STARTUPINFOW>() as u32,
        ..Default::default()
    };
    let mut pi = PROCESS_INFORMATION::default();

    let ok = unsafe {
        CreateProcessW(
            None,
            Some(PWSTR(cmd_wide.as_mut_ptr())),
            None,
            None,
            false,
            CREATE_NO_WINDOW,
            None,
            None,
            &si,
            &mut pi,
        )
    };
    if ok.is_ok() {
        unsafe {
            let _ = CloseHandle(pi.hThread);
            let _ = CloseHandle(pi.hProcess);
        }
        true
    } else {
        false
    }
}

struct PipeClientStream(HANDLE);

impl PipeClientStream {
    fn is_alive(&self) -> bool {
        let mut avail = 0u32;
        unsafe { PeekNamedPipe(self.0, None, 0, None, Some(&mut avail), None).is_ok() }
    }
}

impl Read for PipeClientStream {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        let mut read = 0u32;
        unsafe { ReadFile(self.0, Some(buf), Some(&mut read), None) }
            .map_err(|_| io::Error::last_os_error())?;
        Ok(read as usize)
    }
}

impl Write for PipeClientStream {
    fn write(&mut self, buf: &[u8]) -> io::Result<usize> {
        let mut written = 0u32;
        unsafe { WriteFile(self.0, Some(buf), Some(&mut written), None) }
            .map_err(|_| io::Error::last_os_error())?;
        Ok(written as usize)
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

impl Drop for PipeClientStream {
    fn drop(&mut self) {
        unsafe {
            let _ = CloseHandle(self.0);
        }
    }
}

fn to_wide(s: &str) -> Vec<u16> {
    OsStr::new(s)
        .encode_wide()
        .chain(std::iter::once(0))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows::Win32::Foundation::ERROR_PIPE_CONNECTED;
    use windows::Win32::Storage::FileSystem::PIPE_ACCESS_DUPLEX;
    use windows::Win32::System::Pipes::{
        ConnectNamedPipe, CreateNamedPipeW, DisconnectNamedPipe, PIPE_READMODE_BYTE,
        PIPE_TYPE_BYTE, PIPE_UNLIMITED_INSTANCES, PIPE_WAIT,
    };

    #[test]
    fn pipe_client_connects_sends_hello_window_and_bye() {
        let pipe_name = format!(r"\\.\pipe\offtab-addin-test-{}", std::process::id());
        let server_pipe = pipe_name.clone();

        let server = thread::spawn(move || -> Vec<ClientMsg> {
            let wide = to_wide(&server_pipe);
            let h = unsafe {
                CreateNamedPipeW(
                    PCWSTR(wide.as_ptr()),
                    PIPE_ACCESS_DUPLEX,
                    PIPE_TYPE_BYTE | PIPE_READMODE_BYTE | PIPE_WAIT,
                    PIPE_UNLIMITED_INSTANCES,
                    4096,
                    4096,
                    0,
                    None,
                )
            };
            assert!(!h.is_invalid());
            let connected = unsafe { ConnectNamedPipe(h, None) };
            if connected.is_err() {
                assert_eq!(unsafe { GetLastError() }, ERROR_PIPE_CONNECTED);
            }
            let mut stream = PipeClientStream(h);
            write_frame(&mut stream, &HostMsg::Welcome { host_pid: 42 }).unwrap();

            let mut received = Vec::new();
            while let Ok(msg) = read_frame::<_, ClientMsg>(&mut stream) {
                let is_bye = matches!(msg, ClientMsg::Bye { .. });
                received.push(msg);
                if is_bye {
                    break;
                }
            }
            unsafe {
                let _ = DisconnectNamedPipe(h);
            }
            received
        });

        thread::sleep(Duration::from_millis(50));
        let mut client = AddinClient::start_with_pipe(
            AppKind::Word,
            pipe_name,
            None,
            vec![OfficeWindowInfo {
                hwnd: 0x1234,
                title: "BaoCao.docx".into(),
                path: Some(r"C:\tmp\BaoCao.docx".into()),
            }],
        );
        thread::sleep(Duration::from_millis(100));
        client.shutdown();

        let msgs = server.join().unwrap();
        let pid = std::process::id();
        assert_eq!(msgs.len(), 3);
        assert_eq!(
            msgs[0],
            ClientMsg::Hello {
                app: AppKind::Word,
                pid
            }
        );
        assert_eq!(
            msgs[1],
            ClientMsg::WindowOpened {
                app: AppKind::Word,
                pid,
                hwnd: 0x1234,
                title: "BaoCao.docx".into(),
                path: Some(r"C:\tmp\BaoCao.docx".into()),
            }
        );
        assert_eq!(msgs[2], ClientMsg::Bye { pid });
    }
}
