//! The export file written beside a program that exports symbols: an object holding its
//! `.edata`.

use crate::coff::{self, MACHINE_I386};
use crate::exports::{library_name, Table};
use crate::resolve::{text, Program};
use crate::{Input, LinkError, LinkOptions};

const FILE_HEADER: usize = 20;
const SECTION_HEADER: usize = 40;
const MACHINE_32BIT: u16 = 0x100;
/// Identifies the librarian among the tools that built an image.
const LIBRARIAN_ID: u32 = 0x0004_20FF;
const ABSOLUTE: u16 = 0xFFFF;
/// The symbols before those of the name pointers.
const FIXED_SYMBOLS: usize = 6;
const ORDINAL_BASE: u32 = 1;
/// Where the directory keeps the addresses of the DLL name and the three tables.
const DIRECTORY_ADDRESSES: [u32; 4] = [12, 28, 32, 36];

/// The bytes of the export file, or `None` if the inputs export nothing.
pub fn export_file(options: &LinkOptions, inputs: &[Input]) -> Result<Option<Vec<u8>>, LinkError> {
    if options.debug_info {
        unimplemented!("write CodeView debug information into the export file");
    }
    let program = Program::load(options, inputs)?;
    if program.exports.is_empty() {
        return Ok(None);
    }
    write(&program.exports, options).map(Some)
}

fn write(exports: &[Vec<u8>], options: &LinkOptions) -> Result<Vec<u8>, LinkError> {
    let mut table = Table::new(exports, &options.output_name)?;
    let count = table.symbols.len();
    let (_, base_name) = library_name(&options.output_name);
    let descriptor = format!("__IMPORT_DESCRIPTOR_{base_name}").into_bytes();
    let null_descriptor = b"__NULL_IMPORT_DESCRIPTOR".to_vec();
    let thunk_data = format!("\x7f{base_name}_NULL_THUNK_DATA").into_bytes();
    if let Some(name) = table
        .symbols
        .iter()
        .find(|&name| *name == descriptor || *name == null_descriptor)
    {
        unimplemented!(
            "export a name the import library defines itself: {}",
            text(name)
        );
    }

    // The directory: no addresses, which the relocations supply.
    let entries = count as u32;
    for (at, value) in [
        (4, options.timestamp),
        (16, ORDINAL_BASE),
        (20, entries),
        (24, entries),
    ] {
        table.data[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }

    // Long names are kept in the order they were first seen: the exports as given, then the
    // names of the import library.
    let mut strings = Strings::default();
    for name in exports {
        if name.len() > 8 {
            strings.add(name);
        }
    }
    for name in [&descriptor, &null_descriptor, &thunk_data] {
        strings.add(name);
    }

    let mut relocations: Vec<(u32, u32)> = DIRECTORY_ADDRESSES
        .iter()
        .zip(2..)
        .map(|(&at, symbol)| (at, symbol))
        .collect();
    for i in 0..count {
        relocations.push((
            (table.functions + 4 * i) as u32,
            (FIXED_SYMBOLS + count + i) as u32,
        ));
        relocations.push((
            (table.name_pointers + 4 * i) as u32,
            (FIXED_SYMBOLS + i) as u32,
        ));
    }
    // Too many for the header: the first record then holds the number of records.
    let extended = relocations.len() > usize::from(u16::MAX);
    let records = relocations.len() + usize::from(extended);

    let raw = FILE_HEADER + SECTION_HEADER;
    let relocations_at = raw + table.data.len().next_multiple_of(2);
    let symbols_at = relocations_at + 10 * records;
    let symbols = FIXED_SYMBOLS + 2 * count;

    let mut out = Vec::new();
    put16(&mut out, MACHINE_I386);
    put16(&mut out, 1);
    put32(&mut out, options.timestamp);
    put32(&mut out, symbols_at as u32);
    put32(&mut out, symbols as u32);
    put16(&mut out, 0);
    put16(&mut out, MACHINE_32BIT);

    out.extend_from_slice(b".edata\0\0");
    put32(&mut out, 0);
    put32(&mut out, 0);
    put32(&mut out, table.data.len() as u32);
    put32(&mut out, raw as u32);
    put32(&mut out, relocations_at as u32);
    put32(&mut out, 0);
    put16(&mut out, u16::try_from(records).unwrap_or(u16::MAX));
    put16(&mut out, 0);
    let mut flags = coff::INITIALIZED | coff::READ;
    if extended {
        flags |= coff::EXTENDED_RELOCATIONS;
    }
    put32(&mut out, flags);

    out.extend_from_slice(&table.data);
    out.resize(relocations_at, 0);

    if extended {
        put32(&mut out, records as u32);
        put32(&mut out, 0);
        put16(&mut out, coff::REL_ABSOLUTE);
    }
    for (at, symbol) in relocations {
        put32(&mut out, at);
        put32(&mut out, symbol);
        put16(&mut out, coff::REL_DIR32NB);
    }

    let mut symbol = |name: &[u8], value: u32, section: u16, class: u8| {
        if name.len() > 8 {
            put32(&mut out, 0);
            put32(&mut out, strings.add(name));
        } else {
            let mut short = [0; 8];
            short[..name.len()].copy_from_slice(name);
            out.extend_from_slice(&short);
        }
        put32(&mut out, value);
        put16(&mut out, section);
        put16(&mut out, 0);
        out.push(class);
        out.push(0);
    };
    symbol(b"@comp.id", LIBRARIAN_ID, ABSOLUTE, coff::CLASS_STATIC);
    symbol(b".edata", 0, 1, coff::CLASS_STATIC);
    symbol(b"szName", table.dll_name as u32, 1, coff::CLASS_STATIC);
    symbol(b"rgpv", table.functions as u32, 1, coff::CLASS_STATIC);
    symbol(
        b"rgszName",
        table.name_pointers as u32,
        1,
        coff::CLASS_STATIC,
    );
    symbol(b"rgwOrd", table.ordinals as u32, 1, coff::CLASS_STATIC);
    for &(name, ordinal) in &table.names {
        let label = format!("$N{:05}", u32::from(ordinal) + ORDINAL_BASE);
        symbol(label.as_bytes(), name, 1, coff::CLASS_STATIC);
    }
    for name in &table.symbols {
        symbol(name, 0, 0, coff::CLASS_EXTERNAL);
    }

    put32(&mut out, 4 + strings.data.len() as u32);
    out.extend_from_slice(&strings.data);
    Ok(out)
}

/// The string table without its length. A name is kept once.
#[derive(Default)]
struct Strings {
    data: Vec<u8>,
    offsets: std::collections::HashMap<Vec<u8>, u32>,
}

impl Strings {
    /// The offset of the name from the start of the table.
    fn add(&mut self, name: &[u8]) -> u32 {
        if let Some(&offset) = self.offsets.get(name) {
            return offset;
        }
        let offset = 4 + self.data.len() as u32;
        self.data.extend_from_slice(name);
        self.data.push(0);
        self.offsets.insert(name.to_vec(), offset);
        offset
    }
}

fn put16(out: &mut Vec<u8>, value: u16) {
    out.extend_from_slice(&value.to_le_bytes());
}

fn put32(out: &mut Vec<u8>, value: u32) {
    out.extend_from_slice(&value.to_le_bytes());
}
