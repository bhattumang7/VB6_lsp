//! A scratch project folder, the inputs of a build, and a reader of the program.

#![allow(dead_code)]

use std::path::PathBuf;

use vb6_make::build::BuildInput;
use vb6_make::options::BuildEnvironment;
use vb6_make::program::Language;
use vb6_make::settings::Edition;

pub const ICON_IMAGE: [u8; 40] = [40; 40];

/// An icon file holding one 16 by 16 image.
pub fn icon() -> Vec<u8> {
    let mut data = vec![0, 0, 1, 0, 1, 0, 16, 16, 0, 0, 1, 0, 32, 0];
    data.extend_from_slice(&(ICON_IMAGE.len() as u32).to_le_bytes());
    data.extend_from_slice(&22u32.to_le_bytes());
    data.extend_from_slice(&ICON_IMAGE);
    data
}

pub struct Folder {
    pub path: PathBuf,
}

impl Folder {
    pub fn new(test: &str) -> Self {
        let path = std::env::temp_dir().join(format!("vb6-build-{}-{test}", std::process::id()));
        let _ = std::fs::remove_dir_all(&path);
        std::fs::create_dir_all(&path).unwrap();
        Folder { path }
    }

    pub fn write(&self, name: &str, content: &str) {
        std::fs::write(self.path.join(name), content).unwrap();
    }

    pub fn input(&self, project: &str) -> BuildInput {
        BuildInput {
            project_path: self.path.join(project),
            environment: BuildEnvironment {
                edition: Edition::Professional,
                product_directory: self.path.clone(),
                requested_output: None,
                output_directory: None,
            },
            conditional_constants: None,
            default_icon: icon(),
            language: Language {
                library: b"VB6ENU.DLL".to_vec(),
                id: 0x409,
                secondary_library: b"*".to_vec(),
                secondary_id: 0x409,
                registry_override: None,
                override_id: 0,
            },
            code_page: encoding_rs::WINDOWS_1252,
            code_page_id: 1252,
            lcid: 0x409,
            environment_language: 0x409,
            project_id: None,
            library_id: Some([0x5a; 16]),
            new_identifier: next_identifier,
            timestamp: 0x1234_5678,
        }
    }
}

impl Drop for Folder {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.path);
    }
}

thread_local! {
    static IDENTIFIERS: std::cell::Cell<u8> = const { std::cell::Cell::new(0) };
}

/// Identifiers made of one repeated byte: 0xA1, then 0xA2, and so on in each test.
pub fn next_identifier() -> Option<[u8; 16]> {
    IDENTIFIERS.with(|made| {
        made.set(made.get() + 1);
        Some([0xA0 + made.get(); 16])
    })
}

pub fn word(bytes: &[u8], at: usize) -> u16 {
    u16::from_le_bytes(bytes[at..at + 2].try_into().unwrap())
}

pub fn dword(bytes: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap())
}

pub fn utf16(text: &str) -> Vec<u8> {
    text.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

pub struct Section {
    pub name: String,
    pub address: u32,
    pub size: u32,
    pub data: Vec<u8>,
}

pub struct Image {
    pub machine: u16,
    pub time: u32,
    pub characteristics: u16,
    pub base: u32,
    /// The absolute address the program starts at.
    pub entry: u32,
    pub image_version: (u16, u16),
    pub subsystem_version: (u16, u16),
    pub subsystem: u16,
    directories: Vec<(u32, u32)>,
    pub sections: Vec<Section>,
}

impl Image {
    pub fn read(file: &[u8]) -> Self {
        let pe = dword(file, 0x3C) as usize;
        assert_eq!(&file[..2], b"MZ");
        assert_eq!(&file[pe..pe + 4], b"PE\0\0");
        let optional = pe + 24;
        assert_eq!(word(file, optional), 0x10B);
        let base = dword(file, optional + 28);
        let table = optional + usize::from(word(file, pe + 20));
        let sections = (0..usize::from(word(file, pe + 6)))
            .map(|i| {
                let h = &file[table + 40 * i..table + 40 * (i + 1)];
                let name = h[..8]
                    .iter()
                    .take_while(|&&b| b != 0)
                    .map(|&b| b as char)
                    .collect();
                let (size, raw, at) = (dword(h, 8), dword(h, 16) as usize, dword(h, 20) as usize);
                let mut data = file[at..at + raw].to_vec();
                data.resize(raw.max(size as usize), 0);
                Section {
                    name,
                    address: dword(h, 12),
                    size,
                    data,
                }
            })
            .collect();
        Image {
            machine: word(file, pe + 4),
            time: dword(file, pe + 8),
            characteristics: word(file, pe + 22),
            base,
            entry: base + dword(file, optional + 16),
            image_version: (word(file, optional + 44), word(file, optional + 46)),
            subsystem_version: (word(file, optional + 48), word(file, optional + 50)),
            subsystem: word(file, optional + 68),
            directories: (0..16)
                .map(|i| {
                    (
                        dword(file, optional + 96 + 8 * i),
                        dword(file, optional + 100 + 8 * i),
                    )
                })
                .collect(),
            sections,
        }
    }

    fn find(&self, rva: u32) -> Option<(&Section, usize)> {
        let section = self
            .sections
            .iter()
            .find(|s| rva >= s.address && rva < s.address + s.data.len() as u32)?;
        Some((section, (rva - section.address) as usize))
    }

    pub fn contains(&self, address: u32) -> bool {
        self.find(address.wrapping_sub(self.base)).is_some()
    }

    fn rva(&self, rva: u32, length: usize) -> &[u8] {
        let (section, at) = self
            .find(rva)
            .unwrap_or_else(|| panic!("nothing at {rva:#x}"));
        &section.data[at..(at + length).min(section.data.len())]
    }

    /// Bytes at an absolute address.
    pub fn at(&self, address: u32, length: usize) -> &[u8] {
        self.rva(address - self.base, length)
    }

    pub fn dword(&self, address: u32) -> u32 {
        dword(self.at(address, 4), 0)
    }

    fn text(&self, rva: u32) -> String {
        self.rva(rva, 256)
            .iter()
            .take_while(|&&b| b != 0)
            .map(|&b| b as char)
            .collect()
    }

    /// Each library with its functions and the absolute addresses of their slots.
    pub fn imports(&self) -> Vec<(String, Vec<(String, u32)>)> {
        let mut at = self.directories[1].0;
        let mut libraries = Vec::new();
        loop {
            let entry = self.rva(at, 20);
            let (lookup, name, slots) = (dword(entry, 0), dword(entry, 12), dword(entry, 16));
            if name == 0 {
                return libraries;
            }
            let mut functions = Vec::new();
            loop {
                let index = 4 * functions.len() as u32;
                let value = dword(self.rva(lookup + index, 4), 0);
                if value == 0 {
                    break;
                }
                let function = if value & 0x8000_0000 != 0 {
                    format!("#{}", value & 0xFFFF)
                } else {
                    self.text(value + 2)
                };
                functions.push((function, self.base + slots + index));
            }
            libraries.push((self.text(name), functions));
            at += 20;
        }
    }

    /// The numbered resources as (type, name, data), in the directory's order.
    pub fn resources(&self) -> Vec<(u32, u32, Vec<u8>)> {
        let root = self.directories[2].0;
        let entries = |offset: u32| {
            let head = self.rva(root + offset, 16);
            let count = u32::from(word(head, 12)) + u32::from(word(head, 14));
            (0..count)
                .map(|i| {
                    let entry = self.rva(root + offset + 16 + 8 * i, 8);
                    (dword(entry, 0), dword(entry, 4) & 0x7FFF_FFFF)
                })
                .collect::<Vec<_>>()
        };
        let mut found = Vec::new();
        for (kind, names) in entries(0) {
            for (name, languages) in entries(names) {
                for (_, leaf) in entries(languages) {
                    let data = self.rva(root + leaf, 8);
                    let bytes = self.rva(dword(data, 0), dword(data, 4) as usize);
                    found.push((kind, name, bytes.to_vec()));
                }
            }
        }
        found
    }
}
