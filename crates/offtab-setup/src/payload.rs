//! Các file nhị phân đi kèm bộ cài (host + add-in x64/x86).
//! Tạm thời `Payload` được dựng từ tham số; task sau sẽ nhúng thật bằng `include_bytes!`.

use crate::detect::Bitness;

pub struct Payload {
    pub host: &'static [u8],
    pub addin_x64: &'static [u8],
    pub addin_x86: &'static [u8],
}

impl Payload {
    pub fn addin_for(&self, b: Bitness) -> &'static [u8] {
        match b {
            Bitness::X64 => self.addin_x64,
            Bitness::X86 => self.addin_x86,
        }
    }

    pub fn is_complete(&self) -> bool {
        !self.host.is_empty() && !self.addin_x64.is_empty() && !self.addin_x86.is_empty()
    }
}
