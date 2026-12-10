//! Cài đặt dùng chung giữa OffTab Setup (ghi) và add-in trong Office (đọc).
//!
//! Dạng file cờ trong thư mục `%LOCALAPPDATA%\OffTab`, không dùng registry: Office bản
//! Click-to-Run ảo hoá registry của tiến trình nên add-in không thấy `HKCU\Software\OffTab`
//! (đọc ra lỗi 2), còn file trong `%LOCALAPPDATA%` thì thấy.

use std::path::{Path, PathBuf};

/// Có file này thì "Xoá thông tin cá nhân khi lưu" đang bật.
pub const STRIP_FLAG_FILE: &str = "strip-properties.on";

/// Đường dẫn file cờ trong `offtab_dir` (= `%LOCALAPPDATA%\OffTab`).
pub fn strip_flag(offtab_dir: &Path) -> PathBuf {
    offtab_dir.join(STRIP_FLAG_FILE)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::path::Path;

    #[test]
    fn strip_flag_lives_in_the_offtab_folder() {
        assert_eq!(
            strip_flag(Path::new(r"C:\u\AppData\Local\OffTab")),
            Path::new(r"C:\u\AppData\Local\OffTab\strip-properties.on")
        );
    }
}
