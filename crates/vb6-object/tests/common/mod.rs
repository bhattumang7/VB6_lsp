//! Builds the expected bytes of an object field by field.

#![allow(dead_code)]

use vb6_object::{Anchor, ObjectBuilder, SectionFlags, SectionId};

pub const DEBUG: usize = 0;
pub const TEXT: usize = 1;
pub const TEXT_0: usize = 2;
pub const TEXT_2: usize = 3;
pub const RSRC_1: usize = 4;
pub const RSRC_2: usize = 5;
pub const IDATA_2: usize = 6;
pub const IDATA_3: usize = 7;
pub const IDATA_4: usize = 8;
pub const IDATA_5: usize = 9;
pub const IDATA_6: usize = 10;
pub const DRECTVE: usize = 11;
pub const BSS: usize = 12;

pub const DIR32: u16 = 6;
pub const DIR32NB: u16 = 7;
pub const REL32: u16 = 0x14;

pub const TIME: u32 = 0x1234_5678;
pub const FILE: &str = "a.obj";

/// The number of the first symbol after the fixed ones.
pub const FIRST: u32 = 26;

const NAMES: [&str; 13] = [
    ".debug$S", ".text", ".text$0", ".text$2", ".rsrc$01", ".rsrc$02", ".idata$2", ".idata$3", ".idata$4",
    ".idata$5", ".idata$6", ".drectve", ".bss",
];
const CHARACTERISTICS: [u32; 13] = [
    0x4210_0040, 0x6050_0020, 0x6050_0020, 0x6050_0020, 0x4000_0040, 0x4000_0040, 0xC030_0040, 0xC030_0040,
    0xC030_0040, 0xC030_0040, 0xC030_0040, 0x0000_0A00, 0xC040_0080,
];

pub fn words(values: &[u32]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

pub fn shorts(values: &[u16]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

pub fn debug_record(name: &[u8]) -> Vec<u8> {
    let mut bytes = words(&[2]);
    bytes.extend(shorts(&[name.len() as u16 + 7, 9]));
    bytes.extend(words(&[0]));
    bytes.push(name.len() as u8);
    bytes.extend_from_slice(name);
    bytes.extend_from_slice(&[0x30, 0, 0x13, 0x10, 5, 0, 0, 0, 3, 0, 0, 0, 0, 0, 0, 0, 6, 0, 0, 0, 0x36, 0x26, 0x1A]);
    bytes.extend_from_slice(b"Microsoft (R) Visual Basic\0");
    bytes
}

/// A resource directory header.
pub fn directory(version: (u16, u16), named: u16, numbered: u16) -> Vec<u8> {
    let mut bytes = words(&[0, TIME]);
    bytes.extend(shorts(&[version.0, version.1, named, numbered]));
    bytes
}

/// Where a symbol record says the symbol is: a one based section number and a value.
pub fn at(section: usize, value: u32) -> (u16, u32) {
    (section as u16 + 1, value)
}

pub const UNDEFINED: (u16, u32) = (0, 0);

pub struct Expected {
    pub data: [Vec<u8>; 13],
    /// (address, symbol, type); the count record of an overflowing section is not listed.
    pub relocations: [Vec<(u32, u32, u16)>; 13],
    /// Named symbols in table order.
    pub symbols: Vec<(&'static str, (u16, u32))>,
    /// Unnamed places in table order.
    pub places: Vec<(u16, u32)>,
    pub uninitialized: u32,
    pub entry: u32,
}

impl Expected {
    /// An object holding nothing but the code bytes.
    pub fn new(code: &[u8]) -> Self {
        let mut data: [Vec<u8>; 13] = Default::default();
        data[DEBUG] = debug_record(FILE.as_bytes());
        data[TEXT] = code.to_vec();
        data[TEXT_0] = vec![0xE9; 4];
        data[TEXT_2] = vec![0x9E; 4];
        data[RSRC_1] = directory((0, 0), 0, 0);
        data[IDATA_3] = vec![0; 20];
        Expected {
            data,
            relocations: Default::default(),
            symbols: Vec::new(),
            places: Vec::new(),
            uninitialized: 4,
            entry: 0,
        }
    }

    pub fn bytes(&self) -> Vec<u8> {
        let mut body = Vec::new();
        let start = 20 + 13 * 40;
        let mut pointers = [0u32; 13];
        let mut sizes = [0u32; 13];
        for i in 0..13 {
            while body.len() % 4 != 0 {
                body.push(0);
            }
            pointers[i] = (start + body.len()) as u32;
            sizes[i] = self.data[i].len() as u32;
            body.extend_from_slice(&self.data[i]);
        }
        pointers[BSS] = 0;
        sizes[BSS] = self.uninitialized;
        while body.len() % 4 != 0 {
            body.push(0);
        }

        let mut reloc_pointers = [0u32; 13];
        let mut reloc_counts = [0u16; 13];
        let mut flags = CHARACTERISTICS;
        for i in [TEXT, RSRC_1, IDATA_2, IDATA_4, IDATA_5] {
            reloc_pointers[i] = (start + body.len()) as u32;
            let count = self.relocations[i].len() as u32;
            reloc_counts[i] = count.min(0xFFFF) as u16;
            if count >= 0xFFFF && (i == TEXT || i == RSRC_1) {
                flags[i] |= 0x0100_0000;
                body.extend(words(&[count + 1, 0]));
                body.extend(shorts(&[0]));
            }
            for &(address, symbol, kind) in &self.relocations[i] {
                body.extend(words(&[address, symbol]));
                body.extend(shorts(&[kind]));
            }
        }

        let symbol_table = (start + body.len()) as u32;
        let record = |body: &mut Vec<u8>, name: &[u8], value: u32, section: u16, class: u8, aux: u8| {
            let mut field = [0u8; 8];
            field[..name.len()].copy_from_slice(name);
            body.extend_from_slice(&field);
            body.extend(words(&[value]));
            body.extend(shorts(&[section, 0]));
            body.extend_from_slice(&[class, aux]);
        };
        let section = |body: &mut Vec<u8>, i: usize| {
            record(body, NAMES[i].as_bytes(), 0, i as u16 + 1, 3, 1);
            body.extend(words(&[sizes[i]]));
            body.extend(shorts(&[reloc_counts[i]]));
            body.extend_from_slice(&[0; 12]);
        };
        record(&mut body, b"@comp.id", 0x000D_2636, 0xFFFF, 3, 0);
        for i in [DEBUG, TEXT, TEXT_0, TEXT_2, BSS] {
            section(&mut body, i);
        }
        record(&mut body, b"___vbaS", self.entry, 2, 2, 0);
        record(&mut body, b"VB@TEXT", 0, 2, 2, 0);
        record(&mut body, b"VB@BTXT", 0, 3, 2, 0);
        record(&mut body, b"VB@ETXT", 0, 4, 2, 0);
        record(&mut body, b"VB@BSS", 0, 13, 2, 0);
        for i in [RSRC_2, IDATA_2, IDATA_4, IDATA_5, IDATA_6] {
            section(&mut body, i);
        }

        let mut strings = Vec::new();
        for &(name, (section, value)) in &self.symbols {
            let offset = 4 + strings.len() as u32;
            let mut field = words(&[0, offset]);
            field.extend(words(&[value]));
            field.extend(shorts(&[section, 0]));
            field.extend_from_slice(&[2, 0]);
            body.extend(field);
            if !name.starts_with('#') {
                strings.extend(name.chars().map(|c| u8::try_from(u32::from(c)).unwrap()));
                strings.push(0);
            }
        }
        let first_place = FIRST + self.symbols.len() as u32;
        for (number, &(section, value)) in (first_place..).zip(&self.places) {
            record(&mut body, format!("$V{number:06X}").as_bytes(), value, section, 3, 0);
        }
        body.extend(words(&[strings.len() as u32 + 4]));
        body.extend(strings);

        let mut object = shorts(&[0x14C, 13]);
        let symbol_count = first_place + self.places.len() as u32;
        object.extend(words(&[TIME, symbol_table, symbol_count]));
        object.extend(shorts(&[0, 0]));
        for i in 0..13 {
            let mut name = NAMES[i].as_bytes().to_vec();
            name.resize(8, 0);
            object.extend(name);
            object.extend(words(&[0, 0, sizes[i], pointers[i], reloc_pointers[i], 0]));
            object.extend(shorts(&[reloc_counts[i], 0]));
            object.extend(words(&[flags[i]]));
        }
        object.extend(body);
        object
    }
}

pub fn here(section: SectionId, offset: u32) -> Anchor {
    Anchor { section, offset }
}

pub fn code(builder: &mut ObjectBuilder, data: &[u8]) -> SectionId {
    let section = builder.add_section(SectionFlags(0));
    builder.set_data(section, data).unwrap();
    section
}

/// A builder with one code section holding `data`, where the program starts.
pub fn program(data: &[u8]) -> (ObjectBuilder, SectionId) {
    let mut builder = ObjectBuilder::new("MSVBVM60.DLL");
    let section = code(&mut builder, data);
    builder.set_entry(here(section, 0));
    (builder, section)
}

pub fn write(builder: ObjectBuilder) -> Vec<u8> {
    builder.write(FILE, TIME).unwrap()
}

/// A field of a section header.
pub fn header_word(object: &[u8], section: usize, field: usize) -> u32 {
    let at = 20 + 40 * section + field;
    u32::from_le_bytes(object[at..at + 4].try_into().unwrap())
}

/// The content of a section.
pub fn content(object: &[u8], section: usize) -> &[u8] {
    let size = header_word(object, section, 16) as usize;
    let start = header_word(object, section, 20) as usize;
    &object[start..start + size]
}
