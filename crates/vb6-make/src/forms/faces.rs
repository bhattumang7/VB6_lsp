//! The installed font faces, asked of the screen.

use std::ffi::{c_void, CString};

/// The fields of the text metrics before the character set.
#[repr(C)]
struct TextMetrics {
    sizes: [i32; 11],
    characters: [u8; 4],
    styles: [u8; 3],
    pitch_and_family: u8,
    charset: u8,
}

type FontProcedure =
    unsafe extern "system" fn(*const c_void, *const TextMetrics, u32, isize) -> i32;

#[link(name = "user32")]
extern "system" {
    fn GetDC(window: isize) -> isize;
    fn ReleaseDC(window: isize, context: isize) -> i32;
}

#[link(name = "gdi32")]
extern "system" {
    fn EnumFontsA(context: isize, face: *const u8, call: FontProcedure, data: isize) -> i32;
}

/// Keep the character set of the first font listed, and stop.
unsafe extern "system" fn first(
    _font: *const c_void,
    metrics: *const TextMetrics,
    _kind: u32,
    data: isize,
) -> i32 {
    // SAFETY: the system passes its metrics, and `data` is the address `charset` gave.
    unsafe { *(data as *mut Option<u8>) = Some((*metrics).charset) };
    0
}

pub(super) fn charset(name: &[u8]) -> Option<u8> {
    let end = name.iter().position(|&b| b == 0).unwrap_or(name.len());
    let name = CString::new(&name[..end]).ok()?;
    let mut found: Option<u8> = None;
    // SAFETY: the screen's context is released here, the name ends in a NUL, and
    // `found` outlives the enumeration.
    unsafe {
        let screen = GetDC(0);
        EnumFontsA(
            screen,
            name.as_ptr().cast(),
            first,
            std::ptr::from_mut(&mut found) as isize,
        );
        ReleaseDC(0, screen);
    }
    found
}
