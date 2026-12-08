//! Length-prefixed JSON IPC protocol between `offtab-addin` (inside Office) and
//! `offtab-host` (`\\.\pipe\offtab`). Pure Rust (`std::io` + `serde_json`), zero Win32.

use std::io::{Read, Write};

use serde::de::DeserializeOwned;
use serde::{Deserialize, Serialize};

use crate::app::AppKind;
use crate::model::Hwnd;

/// Named pipe endpoint base shared by `offtab-host` and `offtab-addin`.
pub const PIPE_NAME: &str = r"\\.\pipe\offtab";

/// Builds a per-Windows-session named pipe path (`\\.\pipe\offtab-s<session_id>`) so
/// multiple logged-in users or RDP sessions on the same machine never collide.
pub fn session_pipe_name(session_id: u32) -> String {
    format!(r"{PIPE_NAME}-s{session_id}")
}

/// Named mutex guarding single-instance `offtab-host` startup.
pub const HOST_MUTEX_NAME: &str = r"Local\OffTab.Host";

/// Upper bound for a single IPC frame (1 MiB) so corrupt length prefixes cannot OOM.
pub const MAX_FRAME_BYTES: usize = 1024 * 1024;

/// Messages sent from `offtab-addin` (inside Word/Excel/PowerPoint) to `offtab-host`.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(tag = "type")]
pub enum ClientMsg {
    Hello {
        pid: u32,
        app: AppKind,
    },
    WindowOpened {
        pid: u32,
        app: AppKind,
        hwnd: Hwnd,
        title: String,
        path: Option<String>,
    },
    WindowTitleChanged {
        hwnd: Hwnd,
        title: String,
        path: Option<String>,
    },
    WindowActivated {
        hwnd: Hwnd,
    },
    WindowClosed {
        hwnd: Hwnd,
    },
    /// Ctrl+Tab (`forward`) / Ctrl+Shift+Tab pressed in the tabbed document `hwnd`:
    /// switch to the next / previous tab of its strip.
    CycleTab {
        hwnd: Hwnd,
        forward: bool,
    },
    Bye {
        pid: u32,
    },
}

/// Messages sent from `offtab-host` back to `offtab-addin`.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(tag = "type")]
pub enum HostMsg {
    Welcome { host_pid: u32 },
    ShuttingDown,
}

/// Writes one length-prefixed JSON frame (`u32` little-endian byte length + UTF-8 JSON).
pub fn write_frame<W: Write, T: Serialize>(w: &mut W, msg: &T) -> std::io::Result<()> {
    let payload = serde_json::to_vec(msg)
        .map_err(|e| std::io::Error::new(std::io::ErrorKind::InvalidData, e))?;
    if payload.is_empty() || payload.len() > MAX_FRAME_BYTES {
        return Err(std::io::Error::new(
            std::io::ErrorKind::InvalidInput,
            format!("IPC frame size {} out of bounds", payload.len()),
        ));
    }
    w.write_all(&(payload.len() as u32).to_le_bytes())?;
    w.write_all(&payload)?;
    w.flush()
}

/// Reads one length-prefixed JSON frame, rejecting 0-byte and > `MAX_FRAME_BYTES` payloads.
pub fn read_frame<R: Read, T: DeserializeOwned>(r: &mut R) -> std::io::Result<T> {
    let mut len_buf = [0u8; 4];
    r.read_exact(&mut len_buf)?;
    let len = u32::from_le_bytes(len_buf) as usize;
    if len == 0 || len > MAX_FRAME_BYTES {
        return Err(std::io::Error::new(
            std::io::ErrorKind::InvalidData,
            format!("invalid IPC frame length {len}"),
        ));
    }
    let mut payload = vec![0u8; len];
    r.read_exact(&mut payload)?;
    serde_json::from_slice(&payload)
        .map_err(|e| std::io::Error::new(std::io::ErrorKind::InvalidData, e))
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Cursor;

    #[test]
    fn round_trip_every_client_and_host_message_variant() {
        let client_msgs = vec![
            ClientMsg::Hello {
                pid: 4242,
                app: AppKind::Word,
            },
            ClientMsg::WindowOpened {
                pid: 4242,
                app: AppKind::Excel,
                hwnd: 0x0012_3456,
                title: "Budget.xlsx - Excel".into(),
                path: Some(r"C:\Work\Budget.xlsx".into()),
            },
            ClientMsg::WindowTitleChanged {
                hwnd: 0x0012_3456,
                title: "Budget_v2.xlsx - Excel".into(),
                path: Some(r"C:\Work\Budget_v2.xlsx".into()),
            },
            ClientMsg::WindowActivated { hwnd: 0x0012_3456 },
            ClientMsg::WindowClosed { hwnd: 0x0012_3456 },
            ClientMsg::CycleTab {
                hwnd: 0x0012_3456,
                forward: false,
            },
            ClientMsg::Bye { pid: 4242 },
        ];
        for msg in client_msgs {
            let mut buf = Vec::new();
            write_frame(&mut buf, &msg).unwrap();
            let decoded: ClientMsg = read_frame(&mut Cursor::new(&buf)).unwrap();
            assert_eq!(decoded, msg);
        }

        for msg in [HostMsg::Welcome { host_pid: 9001 }, HostMsg::ShuttingDown] {
            let mut buf = Vec::new();
            write_frame(&mut buf, &msg).unwrap();
            let decoded: HostMsg = read_frame(&mut Cursor::new(&buf)).unwrap();
            assert_eq!(decoded, msg);
        }
    }

    #[test]
    fn multiple_back_to_back_frames_decode_in_order() {
        let mut wire = Vec::new();
        let a = ClientMsg::Hello {
            pid: 1,
            app: AppKind::PowerPoint,
        };
        let b = ClientMsg::WindowActivated { hwnd: 77 };
        let c = ClientMsg::Bye { pid: 1 };
        write_frame(&mut wire, &a).unwrap();
        write_frame(&mut wire, &b).unwrap();
        write_frame(&mut wire, &c).unwrap();

        let mut cur = Cursor::new(&wire);
        assert_eq!(read_frame::<_, ClientMsg>(&mut cur).unwrap(), a);
        assert_eq!(read_frame::<_, ClientMsg>(&mut cur).unwrap(), b);
        assert_eq!(read_frame::<_, ClientMsg>(&mut cur).unwrap(), c);
        assert!(read_frame::<_, ClientMsg>(&mut cur).is_err());
    }

    #[test]
    fn rejects_zero_length_and_oversized_frame_without_allocating() {
        let zero = 0u32.to_le_bytes();
        let err = read_frame::<_, ClientMsg>(&mut Cursor::new(&zero)).unwrap_err();
        assert_eq!(err.kind(), std::io::ErrorKind::InvalidData);

        let huge = ((MAX_FRAME_BYTES as u32) + 1).to_le_bytes();
        let err = read_frame::<_, ClientMsg>(&mut Cursor::new(&huge)).unwrap_err();
        assert_eq!(err.kind(), std::io::ErrorKind::InvalidData);
    }

    #[test]
    fn rejects_truncated_payload_and_malformed_json() {
        let mut truncated = Vec::new();
        truncated.extend_from_slice(&50u32.to_le_bytes());
        truncated.extend_from_slice(b"{\"type\":\"Bye\"");
        let err = read_frame::<_, ClientMsg>(&mut Cursor::new(&truncated)).unwrap_err();
        assert_eq!(err.kind(), std::io::ErrorKind::UnexpectedEof);

        let mut bad_json = Vec::new();
        let payload = b"{not json";
        bad_json.extend_from_slice(&(payload.len() as u32).to_le_bytes());
        bad_json.extend_from_slice(payload);
        let err = read_frame::<_, ClientMsg>(&mut Cursor::new(&bad_json)).unwrap_err();
        assert_eq!(err.kind(), std::io::ErrorKind::InvalidData);
    }

    #[test]
    fn json_encoding_is_human_readable_and_tagged() {
        let mut buf = Vec::new();
        write_frame(&mut buf, &ClientMsg::Bye { pid: 123 }).unwrap();
        let json = std::str::from_utf8(&buf[4..]).unwrap();
        assert!(json.contains("\"type\":\"Bye\""));
        assert!(json.contains("\"pid\":123"));
    }

    #[test]
    fn session_pipe_name_appends_windows_session_id() {
        assert_eq!(session_pipe_name(1), r"\\.\pipe\offtab-s1");
        assert_eq!(session_pipe_name(42), r"\\.\pipe\offtab-s42");
    }
}
