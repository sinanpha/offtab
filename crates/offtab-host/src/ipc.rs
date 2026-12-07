use std::collections::HashSet;
use std::io::{self, Read, Write};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc::Sender;
use std::sync::{Arc, Mutex};
use std::thread::{self, JoinHandle};

use offtab_core::app::AppKind;
use offtab_core::ipc::{self, ClientMsg, HostMsg, HOST_MUTEX_NAME, PIPE_NAME};
use windows::core::PCWSTR;
use windows::Win32::Foundation::{
    CloseHandle, GetLastError, ERROR_ALREADY_EXISTS, ERROR_PIPE_CONNECTED, HANDLE, LPARAM, WPARAM,
};
use windows::Win32::Storage::FileSystem::{
    CreateFileW, FlushFileBuffers, ReadFile, WriteFile, FILE_FLAGS_AND_ATTRIBUTES,
    FILE_GENERIC_READ, FILE_GENERIC_WRITE, FILE_SHARE_NONE, OPEN_EXISTING,
};
use windows::Win32::System::Pipes::{
    ConnectNamedPipe, CreateNamedPipeW, DisconnectNamedPipe, PIPE_REJECT_REMOTE_CLIENTS,
    PIPE_TYPE_BYTE, PIPE_UNLIMITED_INSTANCES, PIPE_WAIT,
};
use windows::Win32::System::RemoteDesktop::ProcessIdToSessionId;
use windows::Win32::System::Threading::{
    CreateMutexW, GetCurrentProcessId, GetCurrentThreadId, OpenProcess, WaitForSingleObject,
    INFINITE, PROCESS_SYNCHRONIZE,
};
use windows::Win32::System::IO::CancelIoEx;
use windows::Win32::UI::WindowsAndMessaging::{PostThreadMessageW, WM_APP};

/// Posted to the host UI thread whenever an IPC event is queued so `GetMessageW` wakes immediately.
pub const WM_APP_IPC_WAKE: u32 = WM_APP + 2;

/// `PIPE_ACCESS_DUPLEX` from `winbase.h` (`FILE_FLAGS_AND_ATTRIBUTES(3)`).
const PIPE_ACCESS_DUPLEX: FILE_FLAGS_AND_ATTRIBUTES = FILE_FLAGS_AND_ATTRIBUTES(3);
/// `PIPE_READMODE_BYTE` is `0` in `winbase.h`.
const PIPE_BUF_SIZE: u32 = 16 * 1024;

#[derive(Clone, PartialEq, Eq, Debug)]
pub enum IpcEvent {
    Client(ClientMsg),
    ClientDisconnected { pid: u32, app: AppKind },
    ProcessExited { pid: u32, app: AppKind },
}

/// Process-wide named mutex (`Local\OffTab.Host`) ensuring only one host instance runs.
pub struct HostMutex(HANDLE);

impl HostMutex {
    /// Returns `Ok(Some(mutex))` if acquired, or `Ok(None)` if another host already holds it.
    pub fn acquire() -> windows::core::Result<Option<Self>> {
        let name = to_wide(HOST_MUTEX_NAME);
        // SAFETY: valid null-terminated wide string; returned handle is owned by `HostMutex`.
        let handle = unsafe { CreateMutexW(None, false, PCWSTR(name.as_ptr()))? };
        // SAFETY: immediate GetLastError check right after CreateMutexW.
        if unsafe { GetLastError() } == ERROR_ALREADY_EXISTS {
            let _ = unsafe { CloseHandle(handle) };
            return Ok(None);
        }
        Ok(Some(HostMutex(handle)))
    }
}

impl Drop for HostMutex {
    fn drop(&mut self) {
        if !self.0.is_invalid() {
            // SAFETY: handle uniquely owned by `HostMutex`.
            let _ = unsafe { CloseHandle(self.0) };
        }
    }
}

/// Multi-client Windows Named Pipe server (`\\.\pipe\offtab`) with clean shutdown.
pub struct IpcServer {
    pipe_name: String,
    shutdown: Arc<AtomicBool>,
    active_handles: Arc<Mutex<Vec<usize>>>,
    accept_thread: Option<JoinHandle<()>>,
}

/// Returns the session-scoped Named Pipe endpoint (`\\.\pipe\offtab-s<sid>`) for the
/// current Windows logon session, falling back to `PIPE_NAME` if the session query fails.
pub fn current_session_pipe_name() -> String {
    let mut session_id = 0u32;
    // SAFETY: read-only session ID lookup for the current process.
    let ok = unsafe { ProcessIdToSessionId(GetCurrentProcessId(), &mut session_id) }.is_ok();
    if ok {
        ipc::session_pipe_name(session_id)
    } else {
        PIPE_NAME.to_string()
    }
}

impl IpcServer {
    pub fn start(tx: Sender<IpcEvent>) -> windows::core::Result<Self> {
        // SAFETY: returns calling UI thread's ID so worker threads can wake GetMessageW.
        let wake_tid = unsafe { GetCurrentThreadId() };
        let pipe_name = current_session_pipe_name();
        Self::start_named(&pipe_name, tx, Some(wake_tid))
    }

    pub(crate) fn start_named(
        pipe_name: &str,
        tx: Sender<IpcEvent>,
        wake_tid: Option<u32>,
    ) -> windows::core::Result<Self> {
        // Verify we can create the first pipe instance synchronously on the calling thread
        // before spawning the accept loop, so clients can connect immediately after `start`.
        let first_pipe = create_pipe_instance(pipe_name)?;
        let shutdown = Arc::new(AtomicBool::new(false));
        let active_handles: Arc<Mutex<Vec<usize>>> = Arc::new(Mutex::new(Vec::new()));
        let watched_pids: Arc<Mutex<HashSet<u32>>> = Arc::new(Mutex::new(HashSet::new()));

        let pipe_name_owned = pipe_name.to_string();
        let shutdown_clone = Arc::clone(&shutdown);
        let handles_clone = Arc::clone(&active_handles);

        let accept_thread = thread::Builder::new()
            .name("offtab-ipc-accept".into())
            .spawn(move || {
                accept_loop(
                    pipe_name_owned,
                    first_pipe,
                    tx,
                    wake_tid,
                    shutdown_clone,
                    handles_clone,
                    watched_pids,
                );
            })
            .map_err(|_| windows::core::Error::from_thread())?;

        Ok(Self {
            pipe_name: pipe_name.to_string(),
            shutdown,
            active_handles,
            accept_thread: Some(accept_thread),
        })
    }
}

impl Drop for IpcServer {
    fn drop(&mut self) {
        self.shutdown.store(true, Ordering::Release);

        // Cancel any client reader threads currently blocked in ReadFile.
        if let Ok(handles) = self.active_handles.lock() {
            for &raw in handles.iter() {
                let h = HANDLE(raw as *mut std::ffi::c_void);
                // SAFETY: handle is registered while open; CancelIoEx is safe even if closing.
                let _ = unsafe { CancelIoEx(h, None) };
            }
        }

        // Unblock ConnectNamedPipe on the accept thread with a brief dummy self-connect.
        let name_w = to_wide(&self.pipe_name);
        if let Ok(dummy) = unsafe {
            CreateFileW(
                PCWSTR(name_w.as_ptr()),
                FILE_GENERIC_READ.0 | FILE_GENERIC_WRITE.0,
                FILE_SHARE_NONE,
                None,
                OPEN_EXISTING,
                FILE_FLAGS_AND_ATTRIBUTES(0),
                None,
            )
        } {
            let _ = unsafe { CloseHandle(dummy) };
        }

        if let Some(handle) = self.accept_thread.take() {
            let _ = handle.join();
        }
    }
}

fn accept_loop(
    pipe_name: String,
    first_pipe: usize,
    tx: Sender<IpcEvent>,
    wake_tid: Option<u32>,
    shutdown: Arc<AtomicBool>,
    active_handles: Arc<Mutex<Vec<usize>>>,
    watched_pids: Arc<Mutex<HashSet<u32>>>,
) {
    let mut next_pipe = Some(first_pipe);
    while !shutdown.load(Ordering::Acquire) {
        let pipe_raw = match next_pipe.take() {
            Some(p) => p,
            None => match create_pipe_instance(&pipe_name) {
                Ok(p) => p,
                Err(_) => break,
            },
        };
        let pipe = HANDLE(pipe_raw as *mut std::ffi::c_void);

        // SAFETY: blocking wait for next client connection on valid named pipe handle.
        let connected = match unsafe { ConnectNamedPipe(pipe, None) } {
            Ok(()) => true,
            Err(e) if e.code() == ERROR_PIPE_CONNECTED.to_hresult() => true,
            Err(_) => false,
        };

        if shutdown.load(Ordering::Acquire) || !connected {
            let _ = unsafe { DisconnectNamedPipe(pipe) };
            let _ = unsafe { CloseHandle(pipe) };
            if shutdown.load(Ordering::Acquire) {
                break;
            }
            continue;
        }

        if let Ok(mut list) = active_handles.lock() {
            list.push(pipe_raw);
        }

        let tx_c = tx.clone();
        let handles_c = Arc::clone(&active_handles);
        let pids_c = Arc::clone(&watched_pids);
        let _ = thread::Builder::new()
            .name("offtab-ipc-client".into())
            .spawn(move || {
                handle_client(pipe_raw, tx_c, wake_tid, handles_c, pids_c);
            });
    }
}

fn handle_client(
    pipe_raw: usize,
    tx: Sender<IpcEvent>,
    wake_tid: Option<u32>,
    active_handles: Arc<Mutex<Vec<usize>>>,
    watched_pids: Arc<Mutex<HashSet<u32>>>,
) {
    let mut stream = PipeStream::new(HANDLE(pipe_raw as *mut std::ffi::c_void));
    let _ = ipc::write_frame(
        &mut stream,
        &HostMsg::Welcome {
            host_pid: std::process::id(),
        },
    );

    let mut client_info: Option<(u32, AppKind)> = None;
    let mut saw_bye = false;

    loop {
        match ipc::read_frame::<_, ClientMsg>(&mut stream) {
            Ok(msg) => {
                if let ClientMsg::Hello { pid, app } = msg {
                    client_info = Some((pid, app));
                    spawn_pid_watcher(pid, app, tx.clone(), wake_tid, &watched_pids);
                }
                let is_bye = matches!(msg, ClientMsg::Bye { .. });
                let _ = tx.send(IpcEvent::Client(msg));
                wake_ui(wake_tid);
                if is_bye {
                    saw_bye = true;
                    break;
                }
            }
            Err(_) => break,
        }
    }

    if !saw_bye {
        if let Some((pid, app)) = client_info {
            let _ = tx.send(IpcEvent::ClientDisconnected { pid, app });
            wake_ui(wake_tid);
        }
    }

    if let Ok(mut list) = active_handles.lock() {
        list.retain(|&h| h != pipe_raw);
    }
    // `PipeStream::drop` disconnects and closes the pipe handle cleanly.
}

fn spawn_pid_watcher(
    pid: u32,
    app: AppKind,
    tx: Sender<IpcEvent>,
    wake_tid: Option<u32>,
    watched_pids: &Arc<Mutex<HashSet<u32>>>,
) {
    let inserted = watched_pids
        .lock()
        .map(|mut set| set.insert(pid))
        .unwrap_or(false);
    if !inserted {
        return;
    }

    // SAFETY: SYNCHRONIZE-only open to detect Office crash without sending Bye (spec §7.2).
    let Ok(proc_handle) = (unsafe { OpenProcess(PROCESS_SYNCHRONIZE, false, pid) }) else {
        return;
    };
    let proc_raw = proc_handle.0 as usize;
    let pids_c = Arc::clone(watched_pids);
    let _ = thread::Builder::new()
        .name(format!("offtab-pid-{pid}"))
        .spawn(move || {
            let h = HANDLE(proc_raw as *mut std::ffi::c_void);
            // SAFETY: valid process handle with SYNCHRONIZE right.
            let _ = unsafe { WaitForSingleObject(h, INFINITE) };
            let _ = unsafe { CloseHandle(h) };
            if let Ok(mut set) = pids_c.lock() {
                set.remove(&pid);
            }
            let _ = tx.send(IpcEvent::ProcessExited { pid, app });
            wake_ui(wake_tid);
        });
}

fn wake_ui(wake_tid: Option<u32>) {
    if let Some(tid) = wake_tid {
        // SAFETY: wakes the host UI thread's GetMessageW loop immediately.
        let _ = unsafe { PostThreadMessageW(tid, WM_APP_IPC_WAKE, WPARAM(0), LPARAM(0)) };
    }
}

fn create_pipe_instance(pipe_name: &str) -> windows::core::Result<usize> {
    let name_w = to_wide(pipe_name);
    // SAFETY: valid null-terminated pipe name; local-only synchronous duplex byte pipe.
    let h = unsafe {
        CreateNamedPipeW(
            PCWSTR(name_w.as_ptr()),
            PIPE_ACCESS_DUPLEX,
            PIPE_TYPE_BYTE | PIPE_WAIT | PIPE_REJECT_REMOTE_CLIENTS,
            PIPE_UNLIMITED_INSTANCES,
            PIPE_BUF_SIZE,
            PIPE_BUF_SIZE,
            0,
            None,
        )
    };
    if h.is_invalid() {
        Err(windows::core::Error::from_thread())
    } else {
        Ok(h.0 as usize)
    }
}

fn to_wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

struct PipeStream {
    handle: HANDLE,
    is_server: bool,
}

impl PipeStream {
    fn new(handle: HANDLE) -> Self {
        Self {
            handle,
            is_server: true,
        }
    }
}

impl Drop for PipeStream {
    fn drop(&mut self) {
        if !self.handle.is_invalid() {
            if self.is_server {
                let _ = unsafe { DisconnectNamedPipe(self.handle) };
            }
            let _ = unsafe { CloseHandle(self.handle) };
        }
    }
}

impl Read for PipeStream {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        let mut read = 0u32;
        // SAFETY: valid buffer slice and live pipe handle.
        unsafe { ReadFile(self.handle, Some(buf), Some(&mut read), None) }
            .map_err(|e| io::Error::new(io::ErrorKind::BrokenPipe, e.to_string()))?;
        Ok(read as usize)
    }
}

impl Write for PipeStream {
    fn write(&mut self, buf: &[u8]) -> io::Result<usize> {
        let mut written = 0u32;
        // SAFETY: valid buffer slice and live pipe handle.
        unsafe { WriteFile(self.handle, Some(buf), Some(&mut written), None) }
            .map_err(|e| io::Error::new(io::ErrorKind::BrokenPipe, e.to_string()))?;
        Ok(written as usize)
    }

    fn flush(&mut self) -> io::Result<()> {
        // SAFETY: live pipe handle.
        let _ = unsafe { FlushFileBuffers(self.handle) };
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::mpsc;
    use std::time::Duration;

    #[test]
    fn named_pipe_round_trip_delivers_welcome_and_client_messages() {
        let pipe_name = format!(r"\\.\pipe\offtab-test-{}", std::process::id());
        let (tx, rx) = mpsc::channel();
        let server = IpcServer::start_named(&pipe_name, tx, None).unwrap();

        let name_w = to_wide(&pipe_name);
        let client_handle = unsafe {
            CreateFileW(
                PCWSTR(name_w.as_ptr()),
                FILE_GENERIC_READ.0 | FILE_GENERIC_WRITE.0,
                FILE_SHARE_NONE,
                None,
                OPEN_EXISTING,
                FILE_FLAGS_AND_ATTRIBUTES(0),
                None,
            )
        }
        .unwrap();
        let mut client = PipeStream {
            handle: client_handle,
            is_server: false,
        };

        let welcome: HostMsg = ipc::read_frame(&mut client).unwrap();
        assert_eq!(
            welcome,
            HostMsg::Welcome {
                host_pid: std::process::id()
            }
        );

        let hello = ClientMsg::Hello {
            pid: std::process::id(),
            app: AppKind::Word,
        };
        let opened = ClientMsg::WindowOpened {
            pid: std::process::id(),
            app: AppKind::Word,
            hwnd: 0x1234,
            title: "Test.docx - Word".into(),
            path: Some(r"C:\Test.docx".into()),
        };
        let bye = ClientMsg::Bye {
            pid: std::process::id(),
        };

        ipc::write_frame(&mut client, &hello).unwrap();
        ipc::write_frame(&mut client, &opened).unwrap();
        ipc::write_frame(&mut client, &bye).unwrap();
        drop(client);

        assert_eq!(
            rx.recv_timeout(Duration::from_secs(3)).unwrap(),
            IpcEvent::Client(hello)
        );
        assert_eq!(
            rx.recv_timeout(Duration::from_secs(3)).unwrap(),
            IpcEvent::Client(opened)
        );
        assert_eq!(
            rx.recv_timeout(Duration::from_secs(3)).unwrap(),
            IpcEvent::Client(bye)
        );

        // Must shut down cleanly without hanging.
        drop(server);
    }
}
