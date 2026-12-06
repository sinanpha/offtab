use std::ffi::c_void;

use windows::Win32::Foundation::{CloseHandle, HANDLE, HWND};
use windows::Win32::Security::{
    GetSidSubAuthority, GetSidSubAuthorityCount, GetTokenInformation, TokenIntegrityLevel,
    TOKEN_MANDATORY_LABEL, TOKEN_QUERY,
};
use windows::Win32::System::Threading::{
    OpenProcess, OpenProcessToken, PROCESS_QUERY_LIMITED_INFORMATION,
};
use windows::Win32::UI::WindowsAndMessaging::GetWindowThreadProcessId;

/// `SECURITY_MANDATORY_MEDIUM_RID` from `winnt.h`.
const SECURITY_MANDATORY_MEDIUM_RID: u32 = 0x0000_2000;

struct OwnedHandle(HANDLE);

impl Drop for OwnedHandle {
    fn drop(&mut self) {
        if !self.0.is_invalid() {
            // SAFETY: handle was returned by OpenProcess / OpenProcessToken and is uniquely owned.
            let _ = unsafe { CloseHandle(self.0) };
        }
    }
}

/// Returns `true` when the window's owning process runs below Medium integrity
/// (e.g. Office Protected View sandbox). Returns `false` on any query error.
pub fn is_low_integrity(hwnd: HWND) -> bool {
    let mut pid = 0u32;
    // SAFETY: read-only PID lookup; `pid` stays 0 if `hwnd` is invalid.
    unsafe { GetWindowThreadProcessId(hwnd, Some(&mut pid)) };
    if pid == 0 {
        return false;
    }

    // SAFETY: limited read-only query permission; handle is closed by `OwnedHandle`.
    let Ok(proc_handle) = (unsafe { OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) })
    else {
        return false;
    };
    let proc_guard = OwnedHandle(proc_handle);

    let mut token = HANDLE::default();
    // SAFETY: `proc_guard.0` is live; `token` is closed by `OwnedHandle`.
    if unsafe { OpenProcessToken(proc_guard.0, TOKEN_QUERY, &mut token) }.is_err() {
        return false;
    }
    let token_guard = OwnedHandle(token);

    let mut needed = 0u32;
    // SAFETY: size-query call with `None` buffer; expected to fail with ERROR_INSUFFICIENT_BUFFER.
    let _ =
        unsafe { GetTokenInformation(token_guard.0, TokenIntegrityLevel, None, 0, &mut needed) };
    if needed == 0 {
        return false;
    }

    // 8-byte aligned storage for TOKEN_MANDATORY_LABEL on both x86_64 and i686.
    let words = (needed as usize).div_ceil(std::mem::size_of::<u64>());
    let mut buf = vec![0u64; words];
    let buf_bytes = (buf.len() * std::mem::size_of::<u64>()) as u32;
    // SAFETY: `buf` is properly aligned and at least `needed` bytes long.
    if unsafe {
        GetTokenInformation(
            token_guard.0,
            TokenIntegrityLevel,
            Some(buf.as_mut_ptr() as *mut c_void),
            buf_bytes,
            &mut needed,
        )
    }
    .is_err()
    {
        return false;
    }

    // SAFETY: GetTokenInformation succeeded for TokenIntegrityLevel, so the buffer starts
    // with a valid TOKEN_MANDATORY_LABEL whose Sid points inside `buf`.
    unsafe {
        let label = &*(buf.as_ptr() as *const TOKEN_MANDATORY_LABEL);
        let sid = label.Label.Sid;
        let count_ptr = GetSidSubAuthorityCount(sid);
        if count_ptr.is_null() {
            return false;
        }
        let count = *count_ptr;
        if count == 0 {
            return false;
        }
        let rid_ptr = GetSidSubAuthority(sid, (count - 1) as u32);
        if rid_ptr.is_null() {
            return false;
        }
        *rid_ptr < SECURITY_MANDATORY_MEDIUM_RID
    }
}
