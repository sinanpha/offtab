//! "Xoá thông tin cá nhân khi lưu": trước mỗi lần Word/Excel/PowerPoint lưu, xoá các thuộc
//! tính tài liệu dễ lộ danh tính, khi người dùng đã bật trong OffTab Setup.

use windows::Win32::System::Com::IDispatch;

use crate::office::{
    get_dispatch_prop, get_item_dispatch_by_name, get_string_prop, put_bool_prop, put_string_prop,
};

/// Thuộc tính có sẵn (`BuiltInDocumentProperties`) bị xoá chữ. Thuộc tính tuỳ chỉnh không
/// động tới: nhãn bảo mật (sensitivity label) của tổ chức nằm ở đó.
pub(crate) const CLEARED: [&str; 8] = [
    "Title", "Subject", "Author", "Keywords", "Comments", "Category", "Manager", "Company",
];

/// Có file cờ do OffTab Setup ghi trong `%LOCALAPPDATA%\OffTab` (xem `offtab_core::settings`).
/// Kiểm mỗi lần lưu nên bật/tắt có hiệu lực ngay, không cần mở lại Office.
pub(crate) fn enabled() -> bool {
    std::env::var_os("LOCALAPPDATA")
        .is_some_and(|base| enabled_in(&std::path::Path::new(&base).join("OffTab")))
}

fn enabled_in(offtab_dir: &std::path::Path) -> bool {
    offtab_core::settings::strip_flag(offtab_dir).is_file()
}

/// Gọi trong sự kiện "trước khi lưu". Bật tuỳ chọn có sẵn của Office "xoá thông tin cá nhân
/// khỏi thuộc tính khi lưu" (lo phần Office tự ghi lúc lưu: Author, Last saved by…) và xoá chữ
/// các thuộc tính trong [`CLEARED`]. Trả (đã bật tuỳ chọn, số thuộc tính đã xoá).
///
/// # Safety
/// `doc` là Document/Workbook/Presentation còn sống, gọi trên luồng giao diện của Office.
pub(crate) unsafe fn strip_document(doc: &IDispatch) -> (bool, usize) {
    let flag = put_bool_prop(doc, "RemovePersonalInformation", true);
    let mut cleared = 0;
    if let Some(props) = get_dispatch_prop(doc, "BuiltInDocumentProperties") {
        for name in CLEARED {
            let Some(p) = get_item_dispatch_by_name(&props, name) else {
                continue;
            };
            let has_text = get_string_prop(&p, "Value").is_some_and(|v| !v.is_empty());
            if has_text && put_string_prop(&p, "Value", "") {
                cleared += 1;
            }
        }
    }
    (flag, cleared)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn enabled_only_while_the_flag_file_exists() {
        let dir = std::env::temp_dir().join(format!("offtab-strip-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let flag = offtab_core::settings::strip_flag(&dir);
        let _ = std::fs::remove_file(&flag);
        assert!(!enabled_in(&dir));
        std::fs::write(&flag, b"").unwrap();
        assert!(enabled_in(&dir));
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn clears_the_identifying_text_properties_but_not_custom_ones() {
        for name in [
            "Title", "Subject", "Author", "Keywords", "Comments", "Category", "Manager", "Company",
        ] {
            assert!(CLEARED.contains(&name), "{name}");
        }
        // Office ghi lại "Last author" lúc lưu: việc đó do RemovePersonalInformation lo.
        assert!(!CLEARED.contains(&"Last author"));
    }
}
