//! File names given in the system ANSI code page.

use std::path::PathBuf;

#[cfg(windows)]
pub(crate) fn os_path(ansi: &[u8]) -> PathBuf {
    use std::ffi::OsString;
    use std::os::windows::ffi::OsStringExt;

    const CP_ACP: u32 = 0;

    #[link(name = "kernel32")]
    extern "system" {
        fn MultiByteToWideChar(
            code_page: u32,
            flags: u32,
            narrow: *const u8,
            narrow_length: i32,
            wide: *mut u16,
            wide_length: i32,
        ) -> i32;
    }

    let Ok(length) = i32::try_from(ansi.len()) else {
        return PathBuf::new();
    };
    // Every ANSI byte makes at most one UTF-16 unit.
    let mut wide = vec![0u16; ansi.len()];
    // SAFETY: both pointers are valid for the lengths passed with them.
    let written =
        unsafe { MultiByteToWideChar(CP_ACP, 0, ansi.as_ptr(), length, wide.as_mut_ptr(), length) };
    wide.truncate(written.max(0) as usize);
    PathBuf::from(OsString::from_wide(&wide))
}

#[cfg(not(windows))]
pub(crate) fn os_path(ansi: &[u8]) -> PathBuf {
    PathBuf::from(String::from_utf8_lossy(ansi).into_owned())
}
