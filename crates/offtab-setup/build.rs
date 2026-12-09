//! Nhúng payload (host + add-in x64/x86), icon và manifest vào `offtab-setup.exe`.
//!
//! - Payload đọc từ `OFFTAB_PAYLOAD_DIR` (mặc định `<workspace>/target/payload`).
//!   Thiếu file: build `release` thì dừng; profile khác sinh slice rỗng để `cargo test` vẫn chạy.
//! - `.res` (icon nhóm id 1 + RT_MANIFEST id 1) viết thuần Rust rồi link vào exe.
//!   Manifest `asInvoker` ngăn Windows tự đòi UAC vì tên exe chứa "setup".

use std::env;
use std::fs;
use std::path::PathBuf;

#[path = "src/ui/icon_art.rs"]
mod icon_art;

const PAYLOAD_FILES: [(&str, &str); 3] = [
    ("host", "offtab.exe"),
    ("addin_x64", "offtab_addin_x64.dll"),
    ("addin_x86", "offtab_addin_x86.dll"),
];

const MANIFEST: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0">
  <assemblyIdentity type="win32" name="OffTab.Setup" version="1.0.0.0" processorArchitecture="*"/>
  <trustInfo xmlns="urn:schemas-microsoft-com:asm.v3">
    <security>
      <requestedPrivileges>
        <requestedExecutionLevel level="asInvoker" uiAccess="false"/>
      </requestedPrivileges>
    </security>
  </trustInfo>
  <dependency>
    <dependentAssembly>
      <assemblyIdentity type="win32" name="Microsoft.Windows.Common-Controls" version="6.0.0.0" processorArchitecture="*" publicKeyToken="6595b64144ccf1df" language="*"/>
    </dependentAssembly>
  </dependency>
  <compatibility xmlns="urn:schemas-microsoft-com:compatibility.v1">
    <application>
      <supportedOS Id="{8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a}"/>
    </application>
  </compatibility>
  <application xmlns="urn:schemas-microsoft-com:asm.v3">
    <windowsSettings>
      <dpiAware xmlns="http://schemas.microsoft.com/SMI/2005/WindowsSettings">true/pm</dpiAware>
      <dpiAwareness xmlns="http://schemas.microsoft.com/SMI/2016/WindowsSettings">PerMonitorV2</dpiAwareness>
      <activeCodePage xmlns="http://schemas.microsoft.com/SMI/2019/WindowsSettings">UTF-8</activeCodePage>
    </windowsSettings>
  </application>
</assembly>
"#;

fn main() {
    println!("cargo:rerun-if-changed=build.rs");
    println!("cargo:rerun-if-changed=src/ui/icon_art.rs");
    embed_payload();

    let target_os = env::var("CARGO_CFG_TARGET_OS").unwrap_or_default();
    let target_env = env::var("CARGO_CFG_TARGET_ENV").unwrap_or_default();
    if target_os != "windows" || target_env != "msvc" {
        return;
    }

    let icons: Vec<(u32, Vec<u8>)> = icon_art::RESOURCE_SIZES
        .iter()
        .map(|&sz| (sz, encode_icon_dib(sz)))
        .collect();
    let res = build_res_file(&icons, MANIFEST.as_bytes());

    // 32 byte header null của file .res Win32 + dữ liệu không rỗng.
    assert!(res.len() > 64 && res[0..8] == [0, 0, 0, 0, 32, 0, 0, 0]);

    let out_dir = PathBuf::from(env::var("OUT_DIR").expect("OUT_DIR"));
    let res_path = out_dir.join("offtab-setup.res");
    fs::write(&res_path, &res).expect("write offtab-setup.res");
    println!(
        "cargo:rustc-link-arg-bin=offtab-setup={}",
        res_path.display()
    );
}

fn embed_payload() {
    println!("cargo:rerun-if-env-changed=OFFTAB_PAYLOAD_DIR");
    let manifest_dir = PathBuf::from(env::var("CARGO_MANIFEST_DIR").expect("CARGO_MANIFEST_DIR"));
    let dir = match env::var_os("OFFTAB_PAYLOAD_DIR") {
        Some(d) => PathBuf::from(d),
        None => manifest_dir.join("../../target/payload"),
    };
    let release = env::var("PROFILE").map(|p| p == "release").unwrap_or(false);

    let mut fields = String::new();
    let mut missing = Vec::new();
    for (field, file) in PAYLOAD_FILES {
        let path = dir.join(file);
        println!("cargo:rerun-if-changed={}", path.display());
        if path.is_file() {
            let abs = fs::canonicalize(&path).unwrap_or(path);
            let lit = abs.to_string_lossy().replace('\\', "/");
            let lit = lit.strip_prefix("//?/").unwrap_or(&lit).to_string();
            fields.push_str(&format!("{field}: include_bytes!({lit:?}),\n"));
        } else {
            missing.push(path.display().to_string());
            fields.push_str(&format!("{field}: &[],\n"));
        }
    }
    if !missing.is_empty() && release {
        panic!(
            "Thiếu payload khi build release: {}. Hãy chạy scripts/build-release.ps1",
            missing.join(", ")
        );
    }

    // Tên field khớp `Payload`: host, addin_x64, addin_x86.
    let src = format!(
        "Payload {{
{fields}}}
"
    );
    let out_dir = PathBuf::from(env::var("OUT_DIR").expect("OUT_DIR"));
    fs::write(out_dir.join("payload.rs"), src).expect("write payload.rs");
}

fn encode_icon_dib(size: u32) -> Vec<u8> {
    let and_stride = size.div_ceil(32) * 4;
    let image_bytes = size * size * 4 + and_stride * size;
    let mut out = Vec::with_capacity(40 + image_bytes as usize);

    // BITMAPINFOHEADER (40 byte)
    out.extend_from_slice(&40u32.to_le_bytes()); // biSize
    out.extend_from_slice(&(size as i32).to_le_bytes()); // biWidth
    out.extend_from_slice(&((size * 2) as i32).to_le_bytes()); // biHeight (XOR + AND)
    out.extend_from_slice(&1u16.to_le_bytes()); // biPlanes
    out.extend_from_slice(&32u16.to_le_bytes()); // biBitCount
    out.extend_from_slice(&0u32.to_le_bytes()); // biCompression (BI_RGB)
    out.extend_from_slice(&image_bytes.to_le_bytes()); // biSizeImage
    out.extend_from_slice(&0i32.to_le_bytes()); // biXPelsPerMeter
    out.extend_from_slice(&0i32.to_le_bytes()); // biYPelsPerMeter
    out.extend_from_slice(&0u32.to_le_bytes()); // biClrUsed
    out.extend_from_slice(&0u32.to_le_bytes()); // biClrImportant

    let pm = icon_art::render(size);
    let mut and_mask = vec![0u8; (and_stride * size) as usize];
    // BGRA 32-bit, từ dưới lên
    for row in 0..size {
        for col in 0..size {
            let c = pm
                .pixel(col, size - 1 - row)
                .expect("in bounds")
                .demultiply();
            let px = [c.red(), c.green(), c.blue(), c.alpha()];
            out.extend_from_slice(&[px[2], px[1], px[0], px[3]]);
            if px[3] == 0 {
                let byte_idx = (row * and_stride + col / 8) as usize;
                and_mask[byte_idx] |= 0x80 >> (col % 8);
            }
        }
    }
    out.extend_from_slice(&and_mask);
    out
}

fn push_res_entry(buf: &mut Vec<u8>, res_type: u16, res_id: u16, data: &[u8]) {
    buf.extend_from_slice(&(data.len() as u32).to_le_bytes()); // DataSize
    buf.extend_from_slice(&32u32.to_le_bytes()); // HeaderSize
    buf.extend_from_slice(&0xFFFFu16.to_le_bytes()); // Type ordinal marker
    buf.extend_from_slice(&res_type.to_le_bytes());
    buf.extend_from_slice(&0xFFFFu16.to_le_bytes()); // Name ordinal marker
    buf.extend_from_slice(&res_id.to_le_bytes());
    buf.extend_from_slice(&0u32.to_le_bytes()); // DataVersion
    buf.extend_from_slice(&0x1030u16.to_le_bytes()); // MemoryFlags
    buf.extend_from_slice(&0x0409u16.to_le_bytes()); // LanguageId (en-US)
    buf.extend_from_slice(&0u32.to_le_bytes()); // Version
    buf.extend_from_slice(&0u32.to_le_bytes()); // Characteristics
    buf.extend_from_slice(data);
    while !buf.len().is_multiple_of(4) {
        buf.push(0);
    }
}

fn build_res_file(icons: &[(u32, Vec<u8>)], manifest: &[u8]) -> Vec<u8> {
    let mut res = Vec::new();
    // Header null 32 byte bắt buộc ở đầu mọi file .res 32-bit
    res.extend_from_slice(&0u32.to_le_bytes());
    res.extend_from_slice(&32u32.to_le_bytes());
    res.extend_from_slice(&0xFFFFu16.to_le_bytes());
    res.extend_from_slice(&0u16.to_le_bytes());
    res.extend_from_slice(&0xFFFFu16.to_le_bytes());
    res.extend_from_slice(&0u16.to_le_bytes());
    res.extend_from_slice(&[0u8; 16]);

    // RT_ICON = 3 (ID 1..=N)
    for (idx, (_, data)) in icons.iter().enumerate() {
        push_res_entry(&mut res, 3, (idx + 1) as u16, data);
    }

    // RT_GROUP_ICON = 14 (ID 1)
    let mut grp = Vec::with_capacity(6 + icons.len() * 14);
    grp.extend_from_slice(&0u16.to_le_bytes()); // idReserved
    grp.extend_from_slice(&1u16.to_le_bytes()); // idType (1 = icon)
    grp.extend_from_slice(&(icons.len() as u16).to_le_bytes());
    for (idx, &(sz, ref data)) in icons.iter().enumerate() {
        let dim = if sz >= 256 { 0u8 } else { sz as u8 };
        grp.push(dim); // bWidth
        grp.push(dim); // bHeight
        grp.push(0); // bColorCount
        grp.push(0); // bReserved
        grp.extend_from_slice(&1u16.to_le_bytes()); // wPlanes
        grp.extend_from_slice(&32u16.to_le_bytes()); // wBitCount
        grp.extend_from_slice(&(data.len() as u32).to_le_bytes()); // dwBytesInRes
        grp.extend_from_slice(&((idx + 1) as u16).to_le_bytes()); // nID
    }
    push_res_entry(&mut res, 14, 1, &grp);

    // RT_MANIFEST = 24 (ID 1)
    push_res_entry(&mut res, 24, 1, manifest);
    res
}
