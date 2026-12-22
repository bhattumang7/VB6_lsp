//! When two names are one.
//!
//! A project compares names ignoring case, kana type and width, by the rules of its locale.
//! A name that is looked up among the project's names has to hash the same as well, so two
//! spellings the comparison alone takes as equal can still be two names.

use encoding_rs::Encoding;

use crate::name_hash::name_hash;

/// The locale of a project that is being built, which its library declares too.
pub(super) const PROJECT_LCID: u32 = 0;

/// Whether two texts are equal ignoring case, kana type and width.
pub(super) fn same_text(a: &str, b: &str) -> bool {
    a == b || equal_in_locale(a, b)
}

/// Whether two spellings are one name among the project's names.
pub(super) fn same_identifier(a: &str, b: &str, code_page: &'static Encoding) -> bool {
    a == b || (name_hash(a, PROJECT_LCID, code_page) == name_hash(b, PROJECT_LCID, code_page) && same_text(a, b))
}

/// Whether two spellings share one entry among the names of a type library.
pub(super) fn same_library_name(a: &str, b: &str, code_page: &'static Encoding) -> bool {
    a == b
        || (name_hash(a, PROJECT_LCID, code_page) == name_hash(b, PROJECT_LCID, code_page)
            && a.to_lowercase() == b.to_lowercase())
}

#[cfg(windows)]
fn equal_in_locale(a: &str, b: &str) -> bool {
    const IGNORE_CASE: u32 = 0x0000_0001;
    const IGNORE_KANA_TYPE: u32 = 0x0001_0000;
    const IGNORE_WIDTH: u32 = 0x0002_0000;
    const EQUAL: i32 = 2;

    #[link(name = "kernel32")]
    extern "system" {
        fn CompareStringW(locale: u32, flags: u32, a: *const u16, a_len: i32, b: *const u16, b_len: i32) -> i32;
    }

    let wide = |text: &str| text.encode_utf16().chain([0]).collect::<Vec<u16>>();
    let (a, b) = (wide(a), wide(b));
    let flags = IGNORE_CASE | IGNORE_KANA_TYPE | IGNORE_WIDTH;
    // SAFETY: both texts end with a zero, which a length of -1 reads up to.
    let order = unsafe { CompareStringW(PROJECT_LCID, flags, a.as_ptr(), -1, b.as_ptr(), -1) };
    order == EQUAL
}

#[cfg(not(windows))]
fn equal_in_locale(a: &str, b: &str) -> bool {
    if a.is_ascii() && b.is_ascii() {
        return a.eq_ignore_ascii_case(b);
    }
    unimplemented!("compare non-ASCII names as Windows does: {a} and {b}")
}

#[cfg(test)]
#[path = "../tests/names.rs"]
mod tests;
