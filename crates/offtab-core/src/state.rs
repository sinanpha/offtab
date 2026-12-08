//! Persisted host state: window geometry, detached documents and the orphan record that
//! lets a crashed host's successor put stripped windows back.

use std::collections::BTreeMap;
use std::io::Write;
use std::path::{Path, PathBuf};

use serde::{Deserialize, Serialize};

use crate::app::AppKind;
use crate::layout::Rect;
use crate::model::Hwnd;
use crate::style::WindowStyles;

/// A window the host stripped: enough to put it back after a crash.
#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct Orphan {
    pub hwnd: Hwnd,
    pub original: WindowStyles,
    pub original_rect: Rect,
}

#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct GroupGeometry {
    pub rect: Rect,
    pub maximized: bool,
}

/// `BTreeMap` keeps the JSON stable between writes.
#[derive(Debug, Clone, PartialEq, Eq, Default, Serialize, Deserialize)]
pub struct PersistedState {
    pub groups: BTreeMap<AppKind, GroupGeometry>,
    pub orphans: Vec<Orphan>,
}

/// Reads the state file. A missing, unreadable or malformed file yields the default.
pub fn load(path: &Path) -> PersistedState {
    let Ok(bytes) = std::fs::read(path) else {
        return PersistedState::default();
    };
    serde_json::from_slice(&bytes).unwrap_or_default()
}

/// Writes via `<path>.tmp` then `rename`, so a crash mid-write leaves the old file intact.
/// Uses `flush()` (not `sync_all()`) so the UI thread never stalls on `FlushFileBuffers`
/// while still staying atomic and durable across `offtab.exe` process crashes on NTFS.
/// Retries `rename` briefly if Windows Defender / file indexers hold a transient sharing lock.
pub fn save(path: &Path, s: &PersistedState) -> std::io::Result<()> {
    let bytes = serde_json::to_vec_pretty(s)
        .map_err(|e| std::io::Error::new(std::io::ErrorKind::InvalidData, e))?;

    if let Some(parent) = path.parent() {
        if !parent.as_os_str().is_empty() {
            std::fs::create_dir_all(parent)?;
        }
    }

    let mut tmp_os = path.as_os_str().to_os_string();
    tmp_os.push(".tmp");
    let tmp = PathBuf::from(tmp_os);

    let write_res = (|| -> std::io::Result<()> {
        let mut f = std::fs::File::create(&tmp)?;
        f.write_all(&bytes)?;
        f.flush()?;
        Ok(())
    })();
    if let Err(e) = write_res {
        let _ = std::fs::remove_file(&tmp);
        return Err(e);
    }

    let mut last_err = None;
    for attempt in 0..6 {
        match std::fs::rename(&tmp, path) {
            Ok(()) => return Ok(()),
            Err(e) => {
                let retryable = e.kind() == std::io::ErrorKind::PermissionDenied
                    || matches!(e.raw_os_error(), Some(5 | 32));
                last_err = Some(e);
                if !retryable || attempt == 5 {
                    break;
                }
                std::thread::sleep(std::time::Duration::from_millis(5));
            }
        }
    }
    let _ = std::fs::remove_file(&tmp);
    Err(last_err.unwrap_or_else(|| {
        std::io::Error::new(std::io::ErrorKind::Other, "state.json rename failed")
    }))
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::path::PathBuf;
    use std::sync::atomic::{AtomicUsize, Ordering};

    struct TestDir(PathBuf);

    impl std::ops::Deref for TestDir {
        type Target = Path;

        fn deref(&self) -> &Self::Target {
            &self.0
        }
    }

    impl Drop for TestDir {
        fn drop(&mut self) {
            let _ = std::fs::remove_dir_all(&self.0);
        }
    }

    /// Fresh empty directory per call, so parallel tests cannot interfere.
    fn temp_dir() -> TestDir {
        static N: AtomicUsize = AtomicUsize::new(0);
        let dir = std::env::temp_dir().join(format!(
            "offtab-state-test-{}-{}",
            std::process::id(),
            N.fetch_add(1, Ordering::SeqCst)
        ));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(&dir).unwrap();
        TestDir(dir)
    }

    fn rect(l: i32, t: i32, r: i32, b: i32) -> Rect {
        Rect {
            left: l,
            top: t,
            right: r,
            bottom: b,
        }
    }

    fn orphan() -> Orphan {
        Orphan {
            hwnd: 0x1234,
            original: WindowStyles {
                style: 0x14CF_0000,
                ex_style: 0x0000_0110,
            },
            original_rect: rect(10, 20, 810, 620),
        }
    }

    fn full_state() -> PersistedState {
        let mut s = PersistedState::default();
        s.groups.insert(
            AppKind::Word,
            GroupGeometry {
                rect: rect(0, 0, 1000, 700),
                maximized: true,
            },
        );
        s.groups.insert(
            AppKind::PowerPoint,
            GroupGeometry {
                rect: rect(-5, 6, 7, 8),
                maximized: false,
            },
        );
        s.orphans.push(orphan());
        s
    }

    #[test]
    fn round_trip_preserves_everything() {
        let dir = temp_dir();
        let p = dir.join("state.json");
        let s = full_state();
        save(&p, &s).unwrap();
        assert_eq!(load(&p), s);
        // Guard against a vacuous pass: the state really was non-default.
        assert_ne!(s, PersistedState::default());
    }

    #[test]
    fn old_state_with_detached_paths_still_loads() {
        let dir = temp_dir();
        let p = dir.join("state.json");
        let s = full_state();
        let mut json = serde_json::to_value(&s).unwrap();
        json["detached_paths"] = serde_json::json!([r"C:\docs\a.docx"]);
        std::fs::write(&p, serde_json::to_vec(&json).unwrap()).unwrap();
        assert_eq!(load(&p), s);
    }

    #[test]
    fn missing_file_loads_as_default() {
        assert_eq!(
            load(Path::new("khong-ton-tai.json")),
            PersistedState::default()
        );
    }

    // Review Focus #2
    #[test]
    fn corrupt_file_loads_as_default_instead_of_panicking() {
        let dir = temp_dir();
        let cases: [(&str, &[u8]); 5] = [
            ("garbage", b"{ rac rac"),
            ("empty", b""),
            ("invalid_utf8", &[0xFF, 0xFE, 0x00, 0x80]),
            ("wrong_shape", b"[1, 2, 3]"),
            ("wrong_field_types", br#"{"groups": 5, "orphans": "x"}"#),
        ];
        for (name, bytes) in cases {
            let p = dir.join(format!("{name}.json"));
            std::fs::write(&p, bytes).unwrap();
            assert_eq!(load(&p), PersistedState::default(), "case {name}");
        }
        // A directory where a file is expected is "unreadable", not a panic.
        assert_eq!(load(&dir), PersistedState::default());
    }

    #[test]
    fn orphans_survive_a_round_trip() {
        let dir = temp_dir();
        let p = dir.join("state.json");
        let mut s = PersistedState::default();
        s.orphans.push(orphan());
        // Stripped: caption and thick frame gone, so the saved `original` is what restore needs.
        s.orphans.push(Orphan {
            hwnd: -1,
            original: WindowStyles {
                style: 0x9000_0000,
                ex_style: 0x0004_0000,
            },
            original_rect: rect(-1920, -40, 0, 1040),
        });
        save(&p, &s).unwrap();
        let loaded = load(&p);
        assert_eq!(loaded.orphans.len(), 2);
        assert_eq!(loaded.orphans[0].original.style, 0x14CF_0000);
        assert_eq!(loaded.orphans[0].original.ex_style, 0x0000_0110);
        assert_eq!(loaded.orphans[0].original_rect, rect(10, 20, 810, 620));
        assert_eq!(loaded.orphans[1].hwnd, -1);
        assert_eq!(loaded.orphans, s.orphans);
    }

    #[test]
    fn save_is_atomic_and_leaves_no_temp_file() {
        let dir = temp_dir();
        let p = dir.join("state.json");
        // A stale temp file from a crashed earlier run: a plain write to `p` would leave it
        // behind, while write-temp-then-rename consumes it.
        std::fs::write(dir.join("state.json.tmp"), b"half written").unwrap();
        let s = full_state();
        save(&p, &s).unwrap();
        // Overwriting an existing file must work too (rename over the old one).
        save(&p, &PersistedState::default()).unwrap();
        save(&p, &s).unwrap();

        let names: Vec<_> = std::fs::read_dir(&*dir)
            .unwrap()
            .map(|e| e.unwrap().file_name())
            .collect();
        assert_eq!(names, vec![std::ffi::OsString::from("state.json")]);
        assert_eq!(load(&p), s);
    }

    // Ruling R21: AppKind Ord matches AppKind::ALL (Word -> Excel -> PowerPoint).
    #[test]
    fn groups_btree_keys_follow_app_kind_all_order() {
        let dir = temp_dir();
        let p = dir.join("state.json");
        let mut s = PersistedState::default();
        s.groups.insert(
            AppKind::PowerPoint,
            GroupGeometry {
                rect: rect(1, 2, 3, 4),
                maximized: false,
            },
        );
        s.groups.insert(
            AppKind::Word,
            GroupGeometry {
                rect: rect(5, 6, 7, 8),
                maximized: true,
            },
        );
        s.groups.insert(
            AppKind::Excel,
            GroupGeometry {
                rect: rect(9, 10, 11, 12),
                maximized: false,
            },
        );
        save(&p, &s).unwrap();
        let loaded = load(&p);
        let keys: Vec<AppKind> = loaded.groups.keys().copied().collect();
        assert_eq!(keys, AppKind::ALL);
    }
}
