//! Opt-in diagnostic trace for focus / input routing problems.
//!
//! Off unless `%LOCALAPPDATA%\OffTab\trace.on` exists when the host starts; then each call
//! appends one timestamped line to `%LOCALAPPDATA%\OffTab\trace.log`. Costs one branch when off.

use std::fmt::Arguments;
use std::fs::{File, OpenOptions};
use std::io::Write;
use std::sync::{Mutex, OnceLock};
use std::time::Instant;

struct Sink {
    file: Mutex<File>,
    start: Instant,
}

static SINK: OnceLock<Option<Sink>> = OnceLock::new();

fn sink() -> Option<&'static Sink> {
    SINK.get_or_init(|| {
        // Unit tests drive `App` too: never let them write into the user's trace log.
        if cfg!(test) {
            return None;
        }
        let dir = crate::paths::data_dir();
        if !dir.join("trace.on").exists() {
            return None;
        }
        let file = OpenOptions::new()
            .create(true)
            .append(true)
            .open(dir.join("trace.log"))
            .ok()?;
        Some(Sink {
            file: Mutex::new(file),
            start: Instant::now(),
        })
    })
    .as_ref()
}

pub fn log(args: Arguments<'_>) {
    if let Some(s) = sink() {
        if let Ok(mut f) = s.file.lock() {
            let _ = writeln!(
                f,
                "{:>10.1} {}",
                s.start.elapsed().as_secs_f64() * 1000.0,
                args
            );
        }
    }
}
