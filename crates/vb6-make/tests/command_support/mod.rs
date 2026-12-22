//! A scratch installation: the few files of one that a build reads, and a
//! runtime library to bind to.

#![allow(dead_code)]

/// Where the one section of a written file is loaded, from its base.
pub const SECTION: u32 = 0x1000;

/// A 32-bit library of one section, with one data directory in it.
pub fn library(base: u32, time: u32, directory: (usize, u32), section: &[u8]) -> Vec<u8> {
    let raw = section.len().next_multiple_of(0x200);
    let mut file = vec![0; 0x200 + raw];
    let mut put = |at: usize, value: u32, size: usize| {
        file[at..at + size].copy_from_slice(&value.to_le_bytes()[..size]);
    };
    put(0, 0x5A4D, 2);
    put(0x3C, 0x40, 4);
    put(0x40, 0x4550, 4);
    put(0x44, 0x14C, 2); // machine
    put(0x46, 1, 2); // sections
    put(0x48, time, 4);
    put(0x54, 0xE0, 2); // optional header size
    put(0x56, 0x2102, 2); // a library
    let optional = 0x58;
    put(optional, 0x10B, 2);
    put(optional + 2, 6, 1); // linker version
    put(optional + 28, base, 4);
    put(optional + 32, 0x1000, 4);
    put(optional + 36, 0x200, 4);
    put(optional + 40, 4, 2);
    put(optional + 48, 4, 2);
    put(optional + 56, SECTION + (raw as u32).next_multiple_of(0x1000), 4);
    put(optional + 60, 0x200, 4);
    put(optional + 68, 2, 2);
    put(optional + 92, 16, 4);
    put(optional + 96 + 8 * directory.0, SECTION, 4);
    put(optional + 100 + 8 * directory.0, directory.1, 4);
    let header = optional + 0xE0;
    put(header + 8, section.len() as u32, 4);
    put(header + 12, SECTION, 4);
    put(header + 16, raw as u32, 4);
    put(header + 20, 0x200, 4);
    put(header + 36, 0x4000_0040, 4);
    file[header..header + 5].copy_from_slice(b".data");
    file[0x200..0x200 + section.len()].copy_from_slice(section);
    file
}

fn words(values: &[u32]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

/// The section of a resource directory, one language each. `resources` are
/// (type, name, data) in ascending order of type and name.
pub fn resources(resources: &[(u32, u32, Vec<u8>)]) -> Vec<u8> {
    let mut kinds: Vec<u32> = resources.iter().map(|r| r.0).collect();
    kinds.dedup();
    // Flags, time, version and no named entries, then the numbered ones.
    let directory = |count: usize| {
        let mut head = words(&[0, 0, 0, (count as u32) << 16]);
        head.truncate(16);
        head
    };
    let below = 0x8000_0000u32;
    let names_at = 16 + 8 * kinds.len();
    let languages_at = names_at + kinds.len() * 16 + resources.len() * 8;
    let leaves_at = languages_at + resources.len() * 24;
    let mut data_at = leaves_at + resources.len() * 16;

    let mut out = directory(kinds.len());
    let mut names = Vec::new();
    for &kind in &kinds {
        let at = (names_at + names.len()) as u32;
        out.extend(words(&[kind, below | at]));
        let members: Vec<usize> = (0..resources.len()).filter(|&i| resources[i].0 == kind).collect();
        names.extend(directory(members.len()));
        for i in members {
            names.extend(words(&[resources[i].1, below | (languages_at + 24 * i) as u32]));
        }
    }
    out.extend(names);
    for i in 0..resources.len() {
        out.extend(directory(1));
        out.extend(words(&[0x409, (leaves_at + 16 * i) as u32]));
    }
    let mut data = Vec::new();
    for (_, _, content) in resources {
        out.extend(words(&[SECTION + data_at as u32, content.len() as u32, 0, 0]));
        data.extend_from_slice(content);
        data.resize(data.len().next_multiple_of(4), 0);
        data_at = leaves_at + resources.len() * 16 + data.len();
    }
    out.extend(data);
    out
}

/// The string table resources holding `strings`, which are in ascending order.
pub fn strings(strings: &[(u32, &str)]) -> Vec<(u32, u32, Vec<u8>)> {
    let mut blocks: Vec<u32> = strings.iter().map(|s| s.0 / 16 + 1).collect();
    blocks.dedup();
    blocks
        .into_iter()
        .map(|block| {
            let mut data = Vec::new();
            for id in (block - 1) * 16..block * 16 {
                let text = strings.iter().find(|s| s.0 == id).map_or("", |s| s.1);
                data.extend((text.encode_utf16().count() as u16).to_le_bytes());
                data.extend(text.encode_utf16().flat_map(u16::to_le_bytes));
            }
            (6, block, data)
        })
        .collect()
}

pub const RUNTIME_BASE: u32 = 0x6600_0000;
pub const RUNTIME_TIME: u32 = 0x3579_0000;

/// A runtime exporting the three functions a program starts with: ordinal 100
/// at 0x1100, `ProcCallEngine` at 0x1200, `__vbaExceptHandler` at 0x1300.
pub fn runtime() -> Vec<u8> {
    let names: [&[u8]; 3] = [b"MSVBVM60.DLL\0", b"ProcCallEngine\0", b"__vbaExceptHandler\0"];
    let functions = 40;
    let pointers = functions + 12;
    let ordinals = pointers + 8;
    let mut text = ordinals + 4;
    let offsets = names.map(|name| {
        let at = SECTION + text;
        text += name.len() as u32;
        at
    });
    let mut section = words(&[
        0,
        0,
        0,
        offsets[0],
        100,
        3,
        2,
        SECTION + functions,
        SECTION + pointers,
        SECTION + ordinals,
        // The addresses, then the names in order, then their places.
        SECTION + 0x100,
        SECTION + 0x200,
        SECTION + 0x300,
        offsets[1],
        offsets[2],
    ]);
    section.extend([1, 0, 2, 0]);
    section.extend(names.concat());
    let size = section.len() as u32;
    section.resize(0x400, 0);
    library(RUNTIME_BASE, RUNTIME_TIME, (0, size), &section)
}
