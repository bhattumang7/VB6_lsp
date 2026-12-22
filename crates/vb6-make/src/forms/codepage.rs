//! Text between characters and the bytes of the system's ANSI code page, converted
//! by the system itself.

use super::FormError;

/// The characters these bytes stand for. A byte that begins no character reads as
/// the code page's default character.
pub(super) fn widen(bytes: &[u8], code_page: u16) -> Result<Vec<u16>, FormError> {
    if bytes.is_empty() {
        return Ok(Vec::new());
    }
    system::widen(bytes, code_page).ok_or(FormError::NoCodePage(code_page))
}

/// [`widen`] as a string.
pub(super) fn read(bytes: &[u8], code_page: u16) -> Result<String, FormError> {
    Ok(String::from_utf16_lossy(&widen(bytes, code_page)?))
}

/// The bytes of this text; [`FormError::Unmappable`] if the code page does not hold
/// every character of it.
pub(super) fn narrow(text: &str, code_page: u16) -> Result<Vec<u8>, FormError> {
    if text.is_empty() {
        return Ok(Vec::new());
    }
    let units: Vec<u16> = text.encode_utf16().collect();
    let bytes = system::narrow(&units, code_page).ok_or(FormError::NoCodePage(code_page))?;
    // A character the code page has only a substitute for comes back changed.
    if widen(&bytes, code_page)? != units {
        return Err(FormError::Unmappable(text.to_string()));
    }
    Ok(bytes)
}

#[cfg(windows)]
mod system {
    use std::ffi::c_char;
    use std::ptr::{null, null_mut};

    #[link(name = "kernel32")]
    extern "system" {
        fn MultiByteToWideChar(
            code_page: u32,
            flags: u32,
            bytes: *const u8,
            byte_count: i32,
            units: *mut u16,
            unit_count: i32,
        ) -> i32;
        fn WideCharToMultiByte(
            code_page: u32,
            flags: u32,
            units: *const u16,
            unit_count: i32,
            bytes: *mut u8,
            byte_count: i32,
            default: *const c_char,
            used_default: *mut i32,
        ) -> i32;
    }

    pub(super) fn widen(bytes: &[u8], code_page: u16) -> Option<Vec<u16>> {
        let count = i32::try_from(bytes.len()).ok()?;
        let code_page = u32::from(code_page);
        // SAFETY: the input is given with its length, and no output is asked for.
        let needed =
            unsafe { MultiByteToWideChar(code_page, 0, bytes.as_ptr(), count, null_mut(), 0) };
        let mut units = vec![0; usize::try_from(needed).ok().filter(|&n| n > 0)?];
        // SAFETY: the output holds as many units as the call is told.
        let written = unsafe {
            MultiByteToWideChar(code_page, 0, bytes.as_ptr(), count, units.as_mut_ptr(), needed)
        };
        (written == needed).then_some(units)
    }

    pub(super) fn narrow(units: &[u16], code_page: u16) -> Option<Vec<u8>> {
        let count = i32::try_from(units.len()).ok()?;
        let call = |out: *mut u8, size: i32| {
            // SAFETY: the input is given with its length, and the output holds `size`
            // bytes.
            unsafe {
                WideCharToMultiByte(
                    u32::from(code_page),
                    0,
                    units.as_ptr(),
                    count,
                    out,
                    size,
                    null(),
                    null_mut(),
                )
            }
        };
        let needed = call(null_mut(), 0);
        let mut bytes = vec![0; usize::try_from(needed).ok().filter(|&n| n > 0)?];
        (call(bytes.as_mut_ptr(), needed) == needed).then_some(bytes)
    }
}

#[cfg(not(windows))]
mod system {
    pub(super) fn widen(_bytes: &[u8], _code_page: u16) -> Option<Vec<u16>> {
        None
    }

    pub(super) fn narrow(_units: &[u16], _code_page: u16) -> Option<Vec<u8>> {
        None
    }
}
