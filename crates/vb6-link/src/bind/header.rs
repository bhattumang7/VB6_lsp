//! Changes to the headers: room for the table of bound libraries, section protection and
//! the check sum.

use super::pe::{self, set_u32, Pe};
use super::{BindError, IMAGE};

const WRITE: u32 = 0x8000_0000;
const READ: u32 = 0x4000_0000;
const DEBUG_ENTRY: u32 = 28;

/// Puts the table into the unused room of the headers, growing them when the addresses leave
/// space. Returns whether it was stored.
pub(super) fn store(image: &mut Pe, table: &[u8]) -> Result<bool, BindError> {
    let entry = image.directory_entry(pe::BOUND_IMPORTS);
    if image.directory_count() <= pe::BOUND_IMPORTS {
        return Err(BindError::new(
            IMAGE,
            "no directory entry for bound libraries",
        ));
    }
    set_u32(&mut image.data, entry, 0);
    set_u32(&mut image.data, entry + 4, 0);

    let headers = image.size_of_headers();
    // Directories that live in the headers take up their room, in directory order.
    let mut free = image.section_table_end() as u32;
    for index in 0..image.directory_count() {
        let (at, size) = image.directory(index);
        if at < headers && at >= free {
            if index == pe::LOAD_CONFIG {
                return Err(BindError::new(IMAGE, "load configuration in the headers"));
            }
            free = at.wrapping_add(size);
        }
    }
    let unused = headers.wrapping_sub(free);
    let size = table.len() as u32;
    if size > unused {
        let first = image.sections().next().map_or(0, |s| s.address);
        if size > first.wrapping_sub(headers).wrapping_add(unused) {
            return Ok(false);
        }
        let first_in_file = image
            .sections()
            .map(|s| s.pointer)
            .find(|&p| p != 0)
            .map_or(0, |p| p.wrapping_sub(headers).wrapping_add(unused));
        let alignment = image.file_alignment();
        let grown = free.wrapping_add(size).wrapping_add(alignment - 1) & alignment.wrapping_neg();
        if size <= first_in_file {
            set_u32(&mut image.data, image.nt + 0x54, grown);
        } else {
            move_contents(image, grown)?;
        }
    }
    let at = free as usize;
    let target = image
        .data
        .get_mut(at..at + table.len())
        .ok_or_else(|| BindError::new(IMAGE, "headers beyond the end of the file"))?;
    target.copy_from_slice(table);
    set_u32(&mut image.data, entry, free);
    set_u32(&mut image.data, entry + 4, size);
    Ok(true)
}

/// Grows the headers to `headers` bytes, moving everything after them down the file.
fn move_contents(image: &mut Pe, headers: u32) -> Result<(), BindError> {
    let old = image.size_of_headers();
    let length = image.data.len();
    if old as usize > length || headers < old {
        return Err(BindError::new(IMAGE, "headers that cannot be grown"));
    }
    let delta = headers - old;
    image.data.resize(length + delta as usize, 0);

    // Debug records give the place of their data in the file.
    if let Some((at, size)) = image.table(pe::DEBUG, IMAGE)? {
        if size >= DEBUG_ENTRY && size % DEBUG_ENTRY == 0 {
            for n in 0..size / DEBUG_ENTRY {
                let field = at + (n * DEBUG_ENTRY) as usize + 24;
                let value = image.word(field).wrapping_add(delta);
                set_u32(&mut image.data, field, value);
            }
        }
    }
    set_u32(&mut image.data, image.nt + 0x54, headers);
    // The symbol table and the places of each section's data, relocations and line numbers.
    let mut pointers = vec![image.nt + 12];
    pointers.extend(
        image
            .sections()
            .flat_map(|s| [s.at + 20, s.at + 24, s.at + 28]),
    );
    for field in pointers {
        let value = image.word(field);
        if value != 0 {
            set_u32(&mut image.data, field, value.wrapping_add(delta));
        }
    }
    // What the grown part held before stays there.
    image
        .data
        .copy_within(old as usize..length, headers as usize);
    Ok(())
}

/// The first section called `.idata` is made read only if it was writable.
pub(super) fn protect_imports(image: &mut Pe) {
    let found = image.sections().map(|s| s.at).find(|&at| {
        let name = image.data[at..at + 8].split(|&b| b == 0).next();
        name.is_some_and(|n| n.eq_ignore_ascii_case(b".idata"))
    });
    if let Some(at) = found {
        let flags = image.word(at + 36);
        if flags & WRITE != 0 {
            set_u32(&mut image.data, at + 36, flags & !WRITE | READ);
        }
    }
}

/// The sum of the file's 16-bit words with the carries added back, leaving out the check sum
/// itself, plus the length.
pub(super) fn checksum(image: &mut Pe) {
    let field = image.nt + 0x58;
    let skipped = if image.data.starts_with(b"MZ") {
        field..field + 4
    } else {
        0..0
    };
    let mut sum = 0u32;
    for (n, pair) in image.data.chunks(2).enumerate() {
        if skipped.contains(&(2 * n)) {
            continue;
        }
        let word = u16::from_le_bytes([pair[0], pair.get(1).copied().unwrap_or(0)]);
        sum += u32::from(word);
        sum = (sum & 0xFFFF) + (sum >> 16);
    }
    let total = sum.wrapping_add(image.data.len() as u32);
    set_u32(&mut image.data, field, total);
}
