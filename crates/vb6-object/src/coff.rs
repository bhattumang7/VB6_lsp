//! The fixed parts of the COFF object: header, section headers and leading symbols.

const MACHINE_I386: u16 = 0x14C;

pub(crate) const FILE_HEADER_SIZE: usize = 20;
pub(crate) const SECTION_HEADER_SIZE: usize = 40;
pub(crate) const SECTION_COUNT: usize = 13;
pub(crate) const HEADERS_SIZE: usize = FILE_HEADER_SIZE + SECTION_COUNT * SECTION_HEADER_SIZE;

/// Set when a section's relocation count does not fit its header.
pub(crate) const EXTENDED_RELOCATIONS: u32 = 0x0100_0000;

pub(crate) const REL_DIR32: u16 = 6;
pub(crate) const REL_DIR32NB: u16 = 7;
pub(crate) const REL_REL32: u16 = 0x14;

const CLASS_EXTERNAL: u8 = 2;
const CLASS_STATIC: u8 = 3;
const ABSOLUTE_SECTION: u16 = 0xFFFF;
/// Identifies the producing tool to the linker.
const COMPILER_ID: u32 = 0x000D_2636;

/// The sections of the object, in file order.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Part {
    DebugSymbols,
    Text,
    TextStart,
    TextEnd,
    ResourceDirectory,
    ResourceData,
    ImportDirectory,
    ImportTerminator,
    ImportLookup,
    ImportAddress,
    ImportNames,
    Directives,
    Uninitialized,
}

impl Part {
    pub(crate) const ALL: [Part; SECTION_COUNT] = [
        Part::DebugSymbols,
        Part::Text,
        Part::TextStart,
        Part::TextEnd,
        Part::ResourceDirectory,
        Part::ResourceData,
        Part::ImportDirectory,
        Part::ImportTerminator,
        Part::ImportLookup,
        Part::ImportAddress,
        Part::ImportNames,
        Part::Directives,
        Part::Uninitialized,
    ];

    /// The one-based section number used by symbols.
    pub(crate) fn number(self) -> u16 {
        self as u16 + 1
    }

    fn name(self) -> &'static [u8] {
        match self {
            Part::DebugSymbols => b".debug$S",
            Part::Text => b".text",
            Part::TextStart => b".text$0",
            Part::TextEnd => b".text$2",
            Part::ResourceDirectory => b".rsrc$01",
            Part::ResourceData => b".rsrc$02",
            Part::ImportDirectory => b".idata$2",
            Part::ImportTerminator => b".idata$3",
            Part::ImportLookup => b".idata$4",
            Part::ImportAddress => b".idata$5",
            Part::ImportNames => b".idata$6",
            Part::Directives => b".drectve",
            Part::Uninitialized => b".bss",
        }
    }

    pub(crate) fn characteristics(self) -> u32 {
        match self {
            Part::DebugSymbols => 0x4210_0040,
            Part::Text | Part::TextStart | Part::TextEnd => 0x6050_0020,
            Part::ResourceDirectory | Part::ResourceData => 0x4000_0040,
            Part::ImportDirectory
            | Part::ImportTerminator
            | Part::ImportLookup
            | Part::ImportAddress
            | Part::ImportNames => 0xC030_0040,
            Part::Directives => 0x0000_0A00,
            Part::Uninitialized => 0xC040_0080,
        }
    }
}

#[derive(Debug, Clone, Copy, Default)]
pub(crate) struct SectionHeader {
    pub(crate) size: u32,
    pub(crate) data: u32,
    pub(crate) relocations: u32,
    pub(crate) relocation_count: u16,
    pub(crate) extended: bool,
}

pub(crate) fn file_header(timestamp: u32, symbols: u32, symbol_count: u32) -> Vec<u8> {
    let mut bytes = Vec::with_capacity(FILE_HEADER_SIZE);
    bytes.extend_from_slice(&MACHINE_I386.to_le_bytes());
    bytes.extend_from_slice(&(SECTION_COUNT as u16).to_le_bytes());
    for value in [timestamp, symbols, symbol_count] {
        bytes.extend_from_slice(&value.to_le_bytes());
    }
    // No optional header, no characteristics.
    bytes.extend_from_slice(&[0; 4]);
    bytes
}

pub(crate) fn section_header(part: Part, header: &SectionHeader) -> Vec<u8> {
    let mut bytes = part.name().to_vec();
    bytes.resize(8, 0);
    // Virtual size and address are zero in an object; there are no line numbers.
    for value in [0, 0, header.size, header.data, header.relocations, 0] {
        bytes.extend_from_slice(&value.to_le_bytes());
    }
    bytes.extend_from_slice(&header.relocation_count.to_le_bytes());
    bytes.extend_from_slice(&[0, 0]);
    let extended = if header.extended { EXTENDED_RELOCATIONS } else { 0 };
    bytes.extend_from_slice(&(part.characteristics() | extended).to_le_bytes());
    bytes
}

pub(crate) fn relocation(address: u32, symbol: u32, kind: u16) -> [u8; 10] {
    let mut bytes = [0; 10];
    bytes[..4].copy_from_slice(&address.to_le_bytes());
    bytes[4..8].copy_from_slice(&symbol.to_le_bytes());
    bytes[8..].copy_from_slice(&kind.to_le_bytes());
    bytes
}

/// A symbol record. `name` is the eight byte name field.
pub(crate) fn symbol(name: [u8; 8], value: u32, section: u16, class: u8, aux: u8) -> [u8; 18] {
    let mut bytes = [0; 18];
    bytes[..8].copy_from_slice(&name);
    bytes[8..12].copy_from_slice(&value.to_le_bytes());
    bytes[12..14].copy_from_slice(&section.to_le_bytes());
    bytes[16] = class;
    bytes[17] = aux;
    bytes
}

fn short_name(name: &[u8]) -> [u8; 8] {
    let mut field = [0; 8];
    let len = name.len().min(8);
    field[..len].copy_from_slice(&name[..len]);
    field
}

/// The record of a named symbol: its name is in the string table.
pub(crate) fn named_symbol(string_offset: u32, value: u32, section: u16) -> [u8; 18] {
    let mut name = [0; 8];
    name[4..].copy_from_slice(&string_offset.to_le_bytes());
    symbol(name, value, section, CLASS_EXTERNAL, 0)
}

/// The record of the unnamed place with symbol number `index`.
pub(crate) fn place_symbol(index: u32, value: u32, section: u16) -> [u8; 18] {
    symbol(short_name(format!("$V{index:06X}").as_bytes()), value, section, CLASS_STATIC, 0)
}

/// The number of records [`fixed_symbols`] produces.
pub(crate) const FIXED_SYMBOLS: u32 = 26;

/// The symbols every object starts with.
pub(crate) fn fixed_symbols(headers: &[SectionHeader; SECTION_COUNT], entry: u32) -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.extend_from_slice(&symbol(*b"@comp.id", COMPILER_ID, ABSOLUTE_SECTION, CLASS_STATIC, 0));
    let section = |bytes: &mut Vec<u8>, part: Part| {
        let header = &headers[part as usize];
        bytes.extend_from_slice(&symbol(short_name(part.name()), 0, part.number(), CLASS_STATIC, 1));
        let mut aux = [0; 18];
        aux[..4].copy_from_slice(&header.size.to_le_bytes());
        aux[4..6].copy_from_slice(&header.relocation_count.to_le_bytes());
        bytes.extend_from_slice(&aux);
    };
    for part in [Part::DebugSymbols, Part::Text, Part::TextStart, Part::TextEnd, Part::Uninitialized] {
        section(&mut bytes, part);
    }
    for (name, value, part) in [
        (&b"___vbaS"[..], entry, Part::Text),
        (b"VB@TEXT", 0, Part::Text),
        (b"VB@BTXT", 0, Part::TextStart),
        (b"VB@ETXT", 0, Part::TextEnd),
        (b"VB@BSS", 0, Part::Uninitialized),
    ] {
        bytes.extend_from_slice(&symbol(short_name(name), value, part.number(), CLASS_EXTERNAL, 0));
    }
    for part in [
        Part::ResourceData,
        Part::ImportDirectory,
        Part::ImportLookup,
        Part::ImportAddress,
        Part::ImportNames,
    ] {
        section(&mut bytes, part);
    }
    bytes
}
