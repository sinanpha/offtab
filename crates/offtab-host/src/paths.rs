use std::path::PathBuf;

/// Directory holding OffTab's runtime data (`%LOCALAPPDATA%\OffTab`).
/// Creates the directory if it does not exist yet.
pub fn data_dir() -> PathBuf {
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
