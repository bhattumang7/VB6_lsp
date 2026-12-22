//! Which control names are one name: the system's own case-blind comparison of the
//! user's locale, on the ANSI bytes.

use super::{value, Environment, FormError};

/// What two spellings of one name agree in.
struct Key {
    bytes: Vec<u8>,
    /// Which list of names it is looked for in.
    bucket: u8,
}

fn key(name: &str, environment: &Environment) -> Result<Key, FormError> {
    let bytes = value::ansi(name, environment.code_page)?;
    let bucket = system::bucket(&bytes).ok_or(FormError::NoCodePage(environment.code_page))?;
    Ok(Key { bytes, bucket })
}

fn matches(a: &Key, b: &Key, environment: &Environment) -> Result<bool, FormError> {
    // With double-byte support, kana type and character width do not tell names apart.
    let double_byte = environment.half_width.is_some();
    Ok(a.bucket == b.bucket
        && system::equal(&a.bytes, &b.bytes, double_byte)
            .ok_or(FormError::NoCodePage(environment.code_page))?)
}

/// Whether two spellings name the same control.
pub(super) fn same(a: &str, b: &str, environment: &Environment) -> Result<bool, FormError> {
    matches(&key(a, environment)?, &key(b, environment)?, environment)
}

/// The names of a form's controls, numbered in the order they come in; each keeps the
/// spelling it came in with.
#[derive(Default)]
pub(super) struct Names {
    entries: Vec<(Key, String)>,
}

impl Names {
    fn position(&self, name: &str, environment: &Environment) -> Result<Option<usize>, FormError> {
        let wanted = key(name, environment)?;
        for (at, (held, _)) in self.entries.iter().enumerate() {
            if matches(held, &wanted, environment)? {
                return Ok(Some(at));
            }
        }
        Ok(None)
    }

    /// Give the name the next number, unless it has one. 255 means no number.
    pub(super) fn add(&mut self, name: &str, environment: &Environment) -> Result<(), FormError> {
        if self.position(name, environment)?.is_none() {
            if self.entries.len() >= usize::from(u8::MAX) {
                return Err(FormError::TooManyControls);
            }
            self.entries
                .push((key(name, environment)?, name.to_string()));
        }
        Ok(())
    }

    /// The number of a name that has been added, and the spelling it is stored with.
    pub(super) fn find(
        &self,
        name: &str,
        environment: &Environment,
    ) -> Result<(u8, &str), FormError> {
        let at = self
            .position(name, environment)?
            .expect("every control's name is numbered");
        let number = u8::try_from(at).map_err(|_| FormError::TooManyControls)?;
        Ok((number, &self.entries[at].1))
    }

    pub(super) fn highest(&self) -> u8 {
        u8::try_from(self.entries.len().saturating_sub(1)).unwrap_or(u8::MAX)
    }
}

#[cfg(windows)]
mod system {
    use std::ffi::{c_char, CString};

    #[link(name = "oleaut32")]
    extern "system" {
        fn LHashValOfNameSysA(system: i32, locale: u32, name: *const c_char) -> u32;
    }

    #[link(name = "kernel32")]
    extern "system" {
        fn GetUserDefaultLCID() -> u32;
        fn lstrcmpiA(a: *const c_char, b: *const c_char) -> i32;
        fn CompareStringA(
            locale: u32,
            flags: u32,
            a: *const c_char,
            a_length: i32,
            b: *const c_char,
            b_length: i32,
        ) -> i32;
    }

    const WIN32: i32 = 1;
    const IGNORE_CASE_KANA_AND_WIDTH: u32 = 0x3_0001;
    const EQUAL: i32 = 2;

    fn terminated(bytes: &[u8]) -> CString {
        let end = bytes.iter().position(|&b| b == 0).unwrap_or(bytes.len());
        CString::new(&bytes[..end]).expect("cut at the first NUL")
    }

    pub(super) fn bucket(name: &[u8]) -> Option<u8> {
        let name = terminated(name);
        // SAFETY: the name ends in a NUL.
        let hash = unsafe { LHashValOfNameSysA(WIN32, GetUserDefaultLCID(), name.as_ptr()) };
        let [low, high, ..] = ((hash >> 16) ^ hash).to_le_bytes();
        Some(low ^ high)
    }

    pub(super) fn equal(a: &[u8], b: &[u8], double_byte: bool) -> Option<bool> {
        let (a, b) = (terminated(a), terminated(b));
        // SAFETY: both end in a NUL.
        Some(unsafe {
            if double_byte {
                CompareStringA(
                    GetUserDefaultLCID(),
                    IGNORE_CASE_KANA_AND_WIDTH,
                    a.as_ptr(),
                    -1,
                    b.as_ptr(),
                    -1,
                ) == EQUAL
            } else {
                lstrcmpiA(a.as_ptr(), b.as_ptr()) == 0
            }
        })
    }
}

#[cfg(not(windows))]
mod system {
    pub(super) fn bucket(_name: &[u8]) -> Option<u8> {
        None
    }

    pub(super) fn equal(_a: &[u8], _b: &[u8], _double_byte: bool) -> Option<bool> {
        None
    }
}
