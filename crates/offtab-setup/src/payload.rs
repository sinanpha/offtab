//! Các file nhị phân đi kèm bộ cài (host + add-in x64/x86).
//! `embedded()` nhúng thật bằng `include_bytes!` qua `OUT_DIR/payload.rs` do `build.rs` sinh.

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

/// Payload nhúng vào exe lúc build. Bản debug thiếu file thì trả về các slice rỗng.
pub fn embedded() -> Payload {
    include!(concat!(env!("OUT_DIR"), "/payload.rs"))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn embedded_payload_is_all_or_nothing() {
        let p = embedded();
        assert!(
            p.is_complete()
                || (p.host.is_empty() && p.addin_x64.is_empty() && p.addin_x86.is_empty())
        );
    }
}
