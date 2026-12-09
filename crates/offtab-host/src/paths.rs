use std::path::PathBuf;

/// Directory holding OffTab's runtime data (`%LOCALAPPDATA%\OffTab`).
/// Creates the directory if it does not exist yet.
pub fn data_dir() -> PathBuf {
    // Unit tests must never overwrite the running host's state.json (its orphan records are
    // what restores Office windows after a crash): they get a private directory.
    if cfg!(test) {
        let dir = std::env::temp_dir().join(format!("offtab-host-test-{}", std::process::id()));
        let _ = std::fs::create_dir_all(&dir);
        return dir;
    }
    let base = std::env::var_os("LOCALAPPDATA")
        .filter(|v| !v.is_empty())
        .map(PathBuf::from)
        .or_else(|| {
            std::env::var_os("USERPROFILE")
                .filter(|v| !v.is_empty())
                .map(|u| PathBuf::from(u).join("AppData").join("Local"))
        })
        .unwrap_or_else(std::env::temp_dir);
    let dir = base.join("OffTab");
    let _ = std::fs::create_dir_all(&dir);
    dir
}

/// Path to the persisted state file (`%LOCALAPPDATA%\OffTab\state.json`).
pub fn state_file() -> PathBuf {
    data_dir().join("state.json")
}

/// Directory holding throwaway test documents (`%LOCALAPPDATA%\OffTab\sandbox`).
/// Creates the directory if it does not exist yet.
pub fn sandbox_dir() -> PathBuf {
    let dir = data_dir().join("sandbox");
    let _ = std::fs::create_dir_all(&dir);
    dir
}

/// Lists regular files directly inside `sandbox_dir()`, skipping Office `~$` lock files.
pub fn sandbox_files() -> Vec<String> {
    let dir = sandbox_dir();
    let Ok(entries) = std::fs::read_dir(&dir) else {
        return Vec::new();
    };
    entries
        .filter_map(|e| e.ok())
        .filter(|e| e.file_type().map(|t| t.is_file()).unwrap_or(false))
        .filter(|e| {
            let name = e.file_name();
            !name.to_string_lossy().starts_with("~$")
        })
        .map(|e| e.path().to_string_lossy().into_owned())
        .collect()
}

#[cfg(test)]
mod tests {
    #[test]
    fn tests_keep_their_state_away_from_the_real_data_directory() {
        let real = std::env::var_os("LOCALAPPDATA").map(std::path::PathBuf::from);
        let state = super::state_file();
        assert!(state.starts_with(std::env::temp_dir()), "{state:?}");
        if let Some(real) = real {
            assert!(!state.starts_with(real.join("OffTab")), "{state:?}");
        }
    }
}
