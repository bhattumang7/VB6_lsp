//! Builds input objects and libraries, and the expected bytes of an image.

#![allow(dead_code)]

use vb6_link::{Input, LinkOptions, Subsystem, Version};

pub const TIME: u32 = 0x1234_5678;

pub const TEXT: u32 = 0x6050_0020;
pub const DATA: u32 = 0xC030_0040;
pub const RDATA: u32 = 0x4030_0040;
pub const BSS: u32 = 0xC030_0080;
pub const LNK_COMDAT: u32 = 0x1000;

pub const DIR32: u16 = 6;
pub const DIR32NB: u16 = 7;
pub const SECTION: u16 = 10;
pub const SECREL: u16 = 11;
pub const REL32: u16 = 0x14;

pub const EXTERNAL: u8 = 2;
pub const STATIC: u8 = 3;

pub fn options() -> LinkOptions {
    LinkOptions {
        entry: "main".into(),
        output_name: "p.exe".into(),
        base_address: 0x40_0000,
        subsystem: Subsystem::Windows,
        subsystem_version: Version { major: 4, minor: 0 },
        version: Version { major: 1, minor: 2 },
        dll: false,
        debug_info: false,
        remove_unreferenced: true,
        merges: vec![(".rdata".into(), ".text".into())],
        timestamp: TIME,
    }
}

pub fn dll_options() -> LinkOptions {
    LinkOptions {
        dll: true,
        output_name: "p.dll".into(),
        base_address: 0x1100_0000,
        ..options()
    }
}

pub fn words(values: &[u32]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

pub fn shorts(values: &[u16]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

/// Name, characteristics, data, size and `(offset, symbol, type)` relocations.
type Section = (String, u32, Vec<u8>, u32, Vec<(u32, u32, u16)>);

/// An object written record by record.
#[derive(Default, Clone)]
pub struct Obj {
    sections: Vec<Section>,
    symbols: Vec<[u8; 18]>,
    strings: Vec<u8>,
}

impl Obj {
    pub fn new() -> Self {
        Self::default()
    }

    /// An object that names the tool that made it.
    pub fn made_by(id: u32) -> Self {
        let mut object = Self::new();
        object.symbol("@comp.id", id, -1, STATIC);
        object
    }

    /// Adds a section and returns its one based number.
    pub fn section(&mut self, name: &str, flags: u32, data: &[u8]) -> i16 {
        self.sections.push((
            name.into(),
            flags,
            data.to_vec(),
            data.len() as u32,
            Vec::new(),
        ));
        self.sections.len() as i16
    }

    pub fn uninitialized(&mut self, name: &str, flags: u32, size: u32) -> i16 {
        self.sections
            .push((name.into(), flags, Vec::new(), size, Vec::new()));
        self.sections.len() as i16
    }

    pub fn relocation(&mut self, section: i16, offset: u32, symbol: u32, kind: u16) {
        self.sections[section as usize - 1]
            .4
            .push((offset, symbol, kind));
    }

    fn name(&mut self, name: &str) -> [u8; 8] {
        let mut field = [0; 8];
        if name.len() <= 8 {
            field[..name.len()].copy_from_slice(name.as_bytes());
        } else {
            field[4..].copy_from_slice(&(self.strings.len() as u32 + 4).to_le_bytes());
            self.strings.extend_from_slice(name.as_bytes());
            self.strings.push(0);
        }
        field
    }

    /// Adds a symbol and returns its index.
    pub fn symbol(&mut self, name: &str, value: u32, section: i16, class: u8) -> u32 {
        let mut record = [0; 18];
        record[..8].copy_from_slice(&self.name(name));
        record[8..12].copy_from_slice(&value.to_le_bytes());
        record[12..14].copy_from_slice(&section.to_le_bytes());
        record[16] = class;
        self.symbols.push(record);
        self.symbols.len() as u32 - 1
    }

    /// A weak external standing for the symbol `default` unless `search` finds another.
    pub fn weak(&mut self, name: &str, default: u32, search: u32) -> u32 {
        let index = self.symbol(name, 0, 0, 105);
        self.symbols.last_mut().unwrap()[17] = 1;
        let mut aux = [0; 18];
        aux[..4].copy_from_slice(&default.to_le_bytes());
        aux[4..8].copy_from_slice(&search.to_le_bytes());
        self.symbols.push(aux);
        index
    }

    pub fn external(&mut self, name: &str, value: u32, section: i16) -> u32 {
        self.symbol(name, value, section, EXTERNAL)
    }

    pub fn undefined(&mut self, name: &str) -> u32 {
        self.external(name, 0, 0)
    }

    /// A COMDAT section named by `symbol`; returns the section and the symbol.
    pub fn comdat(&mut self, name: &str, data: &[u8], selection: u8, symbol: &str) -> (i16, u32) {
        let section = self.section(name, TEXT | LNK_COMDAT, data);
        self.section_symbol(section, name, selection, 0);
        let index = self.external(symbol, 0, section);
        (section, index)
    }

    pub fn associative(&mut self, name: &str, data: &[u8], parent: i16) -> i16 {
        let section = self.section(name, DATA | LNK_COMDAT, data);
        self.section_symbol(section, name, 5, parent as u16);
        section
    }

    fn section_symbol(&mut self, section: i16, name: &str, selection: u8, parent: u16) {
        self.symbol(name, 0, section, STATIC);
        self.symbols.last_mut().unwrap()[17] = 1;
        let mut aux = [0; 18];
        aux[12..14].copy_from_slice(&parent.to_le_bytes());
        aux[14] = selection;
        self.symbols.push(aux);
    }

    pub fn bytes(&self) -> Vec<u8> {
        let mut data_at = 20 + 40 * self.sections.len();
        let mut headers = Vec::new();
        let mut body = Vec::new();
        for (name, flags, data, size, relocations) in &self.sections {
            let mut field = name.clone().into_bytes();
            field.resize(8, 0);
            headers.extend(field);
            let pointer = if data.is_empty() { 0 } else { data_at as u32 };
            body.extend(data);
            data_at += data.len();
            let extended = relocations.len() >= 0xFFFF;
            let relocations_at = if relocations.is_empty() {
                0
            } else {
                data_at as u32
            };
            if extended {
                body.extend(words(&[relocations.len() as u32 + 1, 0]));
                body.extend(shorts(&[0]));
                data_at += 10;
            }
            for &(offset, symbol, kind) in relocations {
                body.extend(words(&[offset, symbol]));
                body.extend(shorts(&[kind]));
                data_at += 10;
            }
            headers.extend(words(&[0, 0, *size, pointer, relocations_at, 0]));
            headers.extend(shorts(&[relocations.len().min(0xFFFF) as u16, 0]));
            headers.extend(words(&[flags | if extended { 0x0100_0000 } else { 0 }]));
        }
        let mut bytes = shorts(&[0x14C, self.sections.len() as u16]);
        bytes.extend(words(&[0, data_at as u32, self.symbols.len() as u32, 0]));
        bytes.extend(headers);
        bytes.extend(body);
        for symbol in &self.symbols {
            bytes.extend(symbol);
        }
        bytes.extend(words(&[self.strings.len() as u32 + 4]));
        bytes.extend(&self.strings);
        bytes
    }

    pub fn input(&self, name: &str) -> Input {
        Input {
            name: name.into(),
            data: self.bytes(),
        }
    }
}

fn member(name: &str, content: &[u8]) -> Vec<u8> {
    let mut bytes = format!(
        "{name:<16}{:<12}{:<6}{:<6}{:<8}{:<10}`\n",
        0,
        0,
        0,
        0,
        content.len()
    )
    .into_bytes();
    bytes.extend_from_slice(content);
    if !content.len().is_multiple_of(2) {
        bytes.push(b'\n');
    }
    bytes
}

/// A library of `(member name, symbols, object)`, with the first index only or both.
pub fn library(name: &str, members: &[(&str, &[&str], Obj)], both_indexes: bool) -> Input {
    let mut long_names = Vec::new();
    let mut fields = Vec::new();
    for (member_name, _, _) in members {
        if member_name.len() < 16 {
            fields.push(format!("{member_name}/"));
        } else {
            fields.push(format!("/{}", long_names.len()));
            long_names.extend_from_slice(member_name.as_bytes());
            long_names.push(0);
        }
    }
    let symbols: Vec<(&str, usize)> = members
        .iter()
        .enumerate()
        .flat_map(|(n, m)| m.1.iter().map(move |&s| (s, n)))
        .collect();
    let strings: Vec<u8> = symbols
        .iter()
        .flat_map(|(s, _)| s.bytes().chain([0]))
        .collect();
    let first_len = 4 + 4 * symbols.len() + strings.len();
    let second_len = 8 + 4 * members.len() + 2 * symbols.len() + strings.len();
    let padded = |len: usize| 60 + len + (len & 1);
    let mut at = 8 + padded(first_len);
    if both_indexes {
        at += padded(second_len);
    }
    if !long_names.is_empty() {
        at += padded(long_names.len());
    }
    let mut offsets = Vec::new();
    let mut body = Vec::new();
    for ((_, _, object), field) in members.iter().zip(&fields) {
        offsets.push((at + body.len()) as u32);
        body.extend(member(field, &object.bytes()));
    }
    let mut data = b"!<arch>\n".to_vec();
    let mut first = (symbols.len() as u32).to_be_bytes().to_vec();
    for &(_, n) in &symbols {
        first.extend(offsets[n].to_be_bytes());
    }
    first.extend(&strings);
    data.extend(member("/", &first));
    if both_indexes {
        let mut second = words(&[members.len() as u32]);
        second.extend(words(&offsets));
        second.extend(words(&[symbols.len() as u32]));
        for &(_, n) in &symbols {
            second.extend(shorts(&[n as u16 + 1]));
        }
        second.extend(&strings);
        data.extend(member("/", &second));
    }
    if !long_names.is_empty() {
        data.extend(member("//", &long_names));
    }
    data.extend(body);
    Input {
        name: name.into(),
        data,
    }
}

/// One section header of the expected image and the content at its file offset.
pub struct Sec {
    pub name: &'static str,
    pub size: u32,
    pub rva: u32,
    pub raw: u32,
    pub pointer: u32,
    pub flags: u32,
    /// Written at the file offset; the rest of the raw size is zero.
    pub data: Vec<u8>,
}

pub const TEXT_OUT: u32 = 0x6000_0020;
pub const DATA_OUT: u32 = 0xC000_0040;
pub const RSRC_OUT: u32 = 0x4000_0040;
pub const RELOC_OUT: u32 = 0x4200_0040;

/// Every field of an image that varies.
pub struct Image {
    pub dll: bool,
    /// `(tool, objects)` in the order recorded.
    pub tools: Vec<(u32, u32)>,
    /// Code, initialised and uninitialised data.
    pub sizes: [u32; 3],
    pub entry: u32,
    pub base_of_data: u32,
    pub image_base: u32,
    pub file_alignment: u32,
    pub image_size: u32,
    pub headers_size: u32,
    pub subsystem_version: (u16, u16),
    pub subsystem: u16,
    pub dll_characteristics: u16,
    /// `(index, address, size)`.
    pub directories: Vec<(usize, u32, u32)>,
    pub sections: Vec<Sec>,
}

impl Default for Image {
    fn default() -> Self {
        Image {
            dll: false,
            tools: vec![(0, 1)],
            sizes: [0x1000, 0, 0],
            entry: 0x1000,
            base_of_data: 0,
            image_base: 0x40_0000,
            file_alignment: 0x1000,
            image_size: 0x2000,
            headers_size: 0x1000,
            subsystem_version: (4, 0),
            subsystem: 2,
            dll_characteristics: 0,
            directories: Vec::new(),
            sections: Vec::new(),
        }
    }
}

const STUB_HEADER: [u32; 16] = [
    0x0090_5A4D,
    3,
    4,
    0xFFFF,
    0xB8,
    0,
    0x40,
    0,
    0,
    0,
    0,
    0,
    0,
    0,
    0,
    0,
];

pub fn stub() -> Vec<u8> {
    let mut bytes = words(&STUB_HEADER);
    bytes.extend([
        0x0E, 0x1F, 0xBA, 0x0E, 0, 0xB4, 9, 0xCD, 0x21, 0xB8, 1, 0x4C, 0xCD, 0x21,
    ]);
    bytes.extend(b"This program cannot be run in DOS mode.\r\r\n$");
    bytes.resize(0x80, 0);
    bytes
}

pub fn tool_record(tools: &[(u32, u32)]) -> Vec<u8> {
    let mut key: u32 = 0x80;
    for (i, &b) in stub().iter().enumerate() {
        key = key.wrapping_add(u32::from(b).rotate_left(i as u32 % 32));
    }
    for &(id, count) in tools {
        key = key.wrapping_add(id.rotate_left(count % 32));
    }
    let mut bytes = words(&[0x536E_6144 ^ key, key, key, key]);
    for &(id, count) in tools {
        bytes.extend(words(&[id ^ key, count ^ key]));
    }
    bytes.extend(words(&[0x6863_6952, key]));
    bytes.resize(0x20 + 8 * (tools.len() + (key as usize >> 5) % 3), 0);
    bytes
}

impl Image {
    pub fn bytes(&self) -> Vec<u8> {
        let mut bytes = stub();
        let record = tool_record(&self.tools);
        let pe = 0x80 + record.len() as u32;
        bytes[0x3C..0x40].copy_from_slice(&pe.to_le_bytes());
        bytes.extend(record);
        bytes.extend(b"PE\0\0");
        bytes.extend(shorts(&[0x14C, self.sections.len() as u16]));
        bytes.extend(words(&[TIME, 0, 0]));
        bytes.extend(shorts(&[224, if self.dll { 0x210E } else { 0x010F }]));
        // Optional header.
        bytes.extend(shorts(&[0x10B, 6]));
        bytes.extend(words(&self.sizes));
        bytes.extend(words(&[
            self.entry,
            0x1000,
            self.base_of_data,
            self.image_base,
            0x1000,
            self.file_alignment,
        ]));
        bytes.extend(shorts(&[
            4,
            0,
            1,
            2,
            self.subsystem_version.0,
            self.subsystem_version.1,
        ]));
        bytes.extend(words(&[0, self.image_size, self.headers_size, 0]));
        bytes.extend(shorts(&[self.subsystem, self.dll_characteristics]));
        bytes.extend(words(&[0x10_0000, 0x1000, 0x10_0000, 0x1000, 0, 16]));
        let mut directories = [0u32; 32];
        for &(index, rva, size) in &self.directories {
            directories[2 * index] = rva;
            directories[2 * index + 1] = size;
        }
        bytes.extend(words(&directories));
        for s in &self.sections {
            let mut name = s.name.as_bytes().to_vec();
            name.resize(8, 0);
            bytes.extend(name);
            bytes.extend(words(&[s.size, s.rva, s.raw, s.pointer, 0, 0, 0, s.flags]));
        }
        assert!(bytes.len() <= self.headers_size as usize);
        bytes.resize(self.headers_size as usize, 0);
        for s in &self.sections {
            if s.raw == 0 {
                assert!(s.data.is_empty());
                continue;
            }
            assert_eq!(s.pointer as usize, bytes.len(), "{}", s.name);
            assert!(s.data.len() <= s.raw as usize);
            bytes.extend(&s.data);
            bytes.resize((s.pointer + s.raw) as usize, 0);
        }
        bytes
    }
}

/// Compares images, reporting the first difference.
#[track_caller]
pub fn assert_image(actual: &[u8], expected: &Image) {
    let expected = expected.bytes();
    let first = actual.iter().zip(&expected).position(|(a, b)| a != b);
    if let Some(at) = first {
        let end = (at + 16).min(actual.len()).min(expected.len());
        panic!(
            "differs at {at:#x}: {:02x?} expected {:02x?}",
            &actual[at..end],
            &expected[at..end]
        );
    }
    assert_eq!(actual.len(), expected.len());
}

/// The image of a program that is one `.text` section.
pub fn text_only(tools: Vec<(u32, u32)>, code: Vec<u8>) -> Image {
    Image {
        tools,
        sections: vec![Sec {
            name: ".text",
            size: code.len() as u32,
            rva: 0x1000,
            raw: 0x1000,
            pointer: 0x1000,
            flags: TEXT_OUT,
            data: code,
        }],
        ..Image::default()
    }
}
