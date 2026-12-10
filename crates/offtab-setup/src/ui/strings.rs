//! Mọi chữ hiện trên giao diện (tiếng Việt, giọng spec §5.2).

use crate::install::Stage;
use crate::registry::OfficeApp;

pub const APP_NAME: &str = "OffTab";
pub const TAGLINE: &str = "Thanh tab kiểu Chrome cho Office";
pub const OFFICE_ON_THIS_PC: &str = "Office trên máy này";
pub const NO_ADMIN_NOTE: &str = "Không cần quyền quản trị. Gỡ bất cứ lúc nào.";
pub const NO_OFFICE_REASON: &str = "Không tìm thấy Microsoft Office được hỗ trợ trên máy này.";
pub const NO_PAYLOAD_REASON: &str = "Bản build này thiếu payload.";

pub const INSTALL: &str = "Cài đặt";
pub const INSTALLING: &str = "Đang cài đặt…";
pub const STAGE_COPYING: &str = "Đang chép tệp…";
pub const STAGE_REGISTERING: &str = "Đang đăng ký với Office…";
pub const STAGE_SHORTCUT: &str = "Đang tạo lối tắt…";
pub const STAGE_DONE: &str = "Sắp xong…";
pub const INSTALL_DONE: &str = "Đã cài xong. Mở Word, Excel hoặc PowerPoint để thấy thanh tab.";
pub const UPDATE_DONE: &str = "Đã cập nhật. Mở lại Word, Excel hoặc PowerPoint để dùng bản mới.";
pub const INSTALL_FAILED: &str = "Cài đặt không thành công.";
pub const RETRY: &str = "Thử lại";
pub const DONE: &str = "Xong";
pub const CLOSE: &str = "Đóng";

pub const UPDATE: &str = "Cập nhật";
pub const UPDATE_AVAILABLE: &str = "Có bản mới {v}";

pub const ON: &str = "Bật";
pub const OFF: &str = "Tắt";
pub const STATUS_RUNNING: &str = "Đang chạy";
pub const STATUS_IDLE: &str = "Chưa chạy — sẽ bật khi mở Office";
pub const STATUS_OFF: &str = "Đang tắt";
pub const MASTER_ON_HINT: &str = "Mở lại Word, Excel, PowerPoint để thấy thanh tab";
pub const APP_PENDING: &str = "Có hiệu lực khi mở lại {app}";
pub const STRIP_TITLE: &str = "Xoá thông tin cá nhân khi lưu";
pub const STRIP_DESC: &str = "Tác giả, công ty, tiêu đề, thẻ… trong file Office";
pub const DISABLED_BY_OFFICE: &str = "Office đã tắt OffTab sau một lỗi";
pub const VERSION: &str = "Phiên bản {v}";
pub const WORKING: &str = "Đang áp dụng…";
pub const ERROR_TITLE: &str = "Có lỗi xảy ra";

pub const UNINSTALL: &str = "Gỡ OffTab";
pub const CONFIRM_TITLE: &str = "Gỡ OffTab?";
pub const CONFIRM_BODY: &str = "Cửa sổ Office sẽ trở lại bình thường. Tài liệu không bị ảnh hưởng.";
pub const CONFIRM_YES: &str = "Gỡ";
pub const CONFIRM_NO: &str = "Huỷ";
pub const UNINSTALLING: &str = "Đang gỡ OffTab…";
pub const UNINSTALLED: &str = "Đã gỡ OffTab";
pub const LEFTOVERS: &str = "Còn {n} mục chưa xoá được.";
pub const LEFTOVERS_HINT: &str = "Đóng Office để xoá nốt.";

pub fn update_available(version: &str) -> String {
    UPDATE_AVAILABLE.replace("{v}", version)
}

pub fn app_pending(app: OfficeApp) -> String {
    APP_PENDING.replace("{app}", app.label())
}

pub fn version(v: &str) -> String {
    VERSION.replace("{v}", v)
}

pub fn leftovers(n: usize) -> String {
    format!(
        "{} {LEFTOVERS_HINT}",
        LEFTOVERS.replace("{n}", &n.to_string())
    )
}

pub fn stage_text(stage: Stage) -> &'static str {
    match stage {
        Stage::Copying => STAGE_COPYING,
        Stage::Registering => STAGE_REGISTERING,
        Stage::Shortcut => STAGE_SHORTCUT,
        Stage::Done => STAGE_DONE,
    }
}
