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

/// Whether two full paths are one file: the system's case-blind comparison of the
/// user's locale, on the ANSI bytes.
pub(super) fn same_path(a: &str, b: &str, environment: &Environment) -> Result<bool, FormError> {
    let a = value::ansi(a, environment.code_page)?;
    let b = value::ansi(b, environment.code_page)?;
    system::equal(&a, &b, false).ok_or(FormError::NoCodePage(environment.code_page))
}

/// The names of a form's controls, numbered from 1 in the order they come in. The
/// form's own name is apart from them; its number is 0.
#[derive(Default)]
pub(super) struct Names {
    entries: Vec<Entry>,
}

struct Entry {
    key: Key,
    spelling: String,
    /// The control loaded first under the name, if one has been.
    held_by: Option<Control>,
}

struct Control {
    control_type: String,
    /// Whether it is an element of a control array.
    array: bool,
}

/// What is known of the control that has a name already.
pub(super) struct Holder {
    pub(super) same_class: bool,
    pub(super) array: bool,
}

impl Names {
    fn position(&self, name: &str, environment: &Environment) -> Result<Option<usize>, FormError> {
        let wanted = key(name, environment)?;
        for (at, held) in self.entries.iter().enumerate() {
            if matches(&held.key, &wanted, environment)? {
                return Ok(Some(at));
            }
        }
        Ok(None)
    }

    /// Give the name the next number, unless it has one.
    pub(super) fn add(&mut self, name: &str, environment: &Environment) -> Result<(), FormError> {
        if self.position(name, environment)?.is_some() {
            return Ok(());
        }
        if self.entries.len() + 1 >= usize::from(u8::MAX) {
            return Err(FormError::TooManyControls);
        }
        self.entries.push(Entry {
            key: key(name, environment)?,
            spelling: name.to_string(),
            held_by: None,
        });
        Ok(())
    }

    /// Load a control under a name that has a number. Says whose the name is, if a
    /// control has been loaded under it already.
    pub(super) fn hold(
        &mut self,
        name: &str,
        control_type: &str,
        array: bool,
        environment: &Environment,
    ) -> Result<Option<Holder>, FormError> {
        let at = self
            .position(name, environment)?
            .expect("the name has been added");
        let held_by = &mut self.entries[at].held_by;
        if let Some(control) = held_by {
            return Ok(Some(Holder {
                same_class: control.control_type.eq_ignore_ascii_case(control_type),
                array: control.array,
            }));
        }
        *held_by = Some(Control {
            control_type: control_type.to_string(),
            array,
        });
        Ok(None)
    }

    /// Store the name of a control with a number as it is spelled here.
    pub(super) fn respell(
        &mut self,
        name: &str,
        environment: &Environment,
    ) -> Result<(), FormError> {
        if let Some(at) = self.position(name, environment)? {
            self.entries[at].spelling = name.to_string();
        }
        Ok(())
    }

    /// The number of a control's name that has been added, and the spelling it is
    /// stored with.
    pub(super) fn find(
        &self,
        name: &str,
        environment: &Environment,
    ) -> Result<(u8, &str), FormError> {
        let at = self
            .position(name, environment)?
            .expect("every control's name is numbered");
        let number = u8::try_from(at + 1).map_err(|_| FormError::TooManyControls)?;
        Ok((number, &self.entries[at].spelling))
    }

    pub(super) fn highest(&self) -> u8 {
        u8::try_from(self.entries.len()).unwrap_or(u8::MAX)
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
