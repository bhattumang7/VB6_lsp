//! Addresses, relocations and the bytes of the image.

use std::collections::BTreeMap;

use crate::coff;
use crate::resolve::{Definition, Program, SectionRef};
use crate::sections::OutputSection;
use crate::{LinkError, LinkOptions, Subsystem, Version};

/// The DOS program that says this one needs Windows.
const DOS_STUB: [u8; 128] =
    *b"MZ\x90\0\x03\0\0\0\x04\0\0\0\xFF\xFF\0\0\xB8\0\0\0\0\0\0\0\x40\0\0\0\0\0\0\0\
\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\
\x0E\x1F\xBA\x0E\0\xB4\x09\xCD\x21\xB8\x01\x4C\xCD\x21This program cannot be run in DOS mode.\
\x0D\x0D\x0A$\0\0\0\0\0\0\0";

const FILE_HEADER: usize = 20;
const OPTIONAL_HEADER: usize = 224;
const SECTION_HEADER: usize = 40;
const SECTION_ALIGNMENT: u32 = 0x1000;
const DIRECTORIES: usize = 16;
const EXPORTS: usize = 0;
const IMPORTS: usize = 1;
const RESOURCES: usize = 2;
const BASE_RELOCATIONS: usize = 5;
const IMPORT_ADDRESSES: usize = 12;
const IMPORT_DESCRIPTOR: u32 = 20;
const HIGH_LOW: u16 = 3;

fn align(value: u64, boundary: u32) -> u64 {
    value.next_multiple_of(u64::from(boundary))
}

fn word(value: u64) -> Result<u32, LinkError> {
    u32::try_from(value).map_err(|_| LinkError::OutputTooLarge)
}

/// An input section at its address.
struct Placed {
    at: SectionRef,
    section: usize,
    rva: u32,
}

#[derive(Default, Clone, Copy)]
struct Header {
    rva: u32,
    virtual_size: u32,
    raw_size: u32,
    pointer: u32,
}

#[derive(Default)]
struct Layout {
    headers: Vec<Header>,
    placed: Vec<Placed>,
    /// Where each input section of the image is, by index into `placed`.
    places: BTreeMap<SectionRef, usize>,
    /// Address and size of each group, by name.
    groups: BTreeMap<Vec<u8>, (u32, u32)>,
    /// Gaps left by alignment: address, length and filling byte.
    gaps: Vec<(u32, u32, u8)>,
    size_of_headers: u32,
    size_of_image: u32,
    size_of_code: u32,
    size_of_initialized: u32,
    size_of_uninitialized: u32,
    base_of_code: u32,
    base_of_data: u32,
    file_size: u32,
}

impl Layout {
    /// Gives `.reloc`, the last section, the size of what was written to it in place of the
    /// room reserved for it.
    fn fit_relocations(&mut self, len: u32, file_alignment: u32) {
        let Some(header) = self.headers.last_mut() else {
            return;
        };
        assert!(
            len <= header.virtual_size,
            "relocations exceed their estimate"
        );
        let reserved = header.virtual_size.next_multiple_of(file_alignment);
        let used = len.next_multiple_of(file_alignment);
        header.virtual_size = len;
        header.raw_size = used;
        self.size_of_initialized -= reserved - used;
        self.size_of_image = (header.rva + len).next_multiple_of(SECTION_ALIGNMENT);
        self.file_size = header.pointer + used;
    }
}

struct Builder<'a> {
    program: &'a Program,
    options: &'a LinkOptions,
    sections: Vec<OutputSection>,
    file_alignment: u32,
    image_base: u32,
}

impl Builder<'_> {
    /// The number of absolute address references in the objects, which sizes `.reloc`.
    fn address_references(&self) -> u64 {
        let sections = self
            .program
            .objects
            .iter()
            .flat_map(|o| &o.sections)
            .filter(|s| !s.removed);
        sections
            .flat_map(|s| &s.relocations)
            .filter(|r| r.kind == coff::REL_DIR32)
            .count() as u64
    }

    fn layout(&self, pe_offset: usize) -> Result<Layout, LinkError> {
        let relocatable = self.options.dll;
        let count = self.sections.len() + usize::from(relocatable);
        let headers = pe_offset + 4 + FILE_HEADER + OPTIONAL_HEADER + count * SECTION_HEADER;
        let mut layout = Layout::default();
        let size_of_headers = align(headers as u64, self.file_alignment);
        layout.size_of_headers = word(size_of_headers)?;
        let mut rva = align(size_of_headers, SECTION_ALIGNMENT);
        layout.base_of_code = word(rva)?;
        let mut file = size_of_headers;
        let (mut code, mut initialized, mut uninitialized) = (0u64, 0u64, 0u64);

        let mut seen_data = false;
        for index in 0..count {
            let start = rva;
            let (flags, end, initialized_end) = if index < self.sections.len() {
                let (end, initialized_end) = self.place(&mut layout, index, start)?;
                (self.sections[index].characteristics, end, initialized_end)
            } else {
                // Room for two bytes per reference and a block header and padding per page.
                let references = self.address_references().max(1);
                let pages = (start - u64::from(layout.base_of_code & !0xFFF) + 0xFFF) >> 12;
                let size = 2 * references + 10 * pages.min(references);
                (
                    coff::INITIALIZED | coff::READ | coff::DISCARDABLE,
                    start + size,
                    start + size,
                )
            };
            let virtual_size = end - start;
            let raw_size = align(initialized_end - start, self.file_alignment);
            let aligned = align(virtual_size, self.file_alignment);
            match flags & coff::CONTENT {
                coff::CODE => code += aligned,
                coff::INITIALIZED => initialized += aligned,
                coff::UNINITIALIZED => uninitialized += aligned,
                _ => {}
            }
            if flags & coff::CONTENT != coff::CODE && !seen_data {
                seen_data = true;
                layout.base_of_data = word(start)?;
            }
            layout.headers.push(Header {
                rva: word(start)?,
                virtual_size: word(virtual_size)?,
                raw_size: word(raw_size)?,
                pointer: if raw_size == 0 { 0 } else { word(file)? },
            });
            file += raw_size;
            rva += align(aligned, SECTION_ALIGNMENT);
            word(rva + u64::from(self.image_base))?;
        }
        layout.size_of_image = word(rva)?;
        layout.size_of_code = word(code)?;
        layout.size_of_initialized = word(initialized)?;
        layout.size_of_uninitialized = word(uninitialized)?;
        layout.file_size = word(file)?;
        Ok(layout)
    }

    /// Places the input sections of one image section. Returns where the section and its
    /// initialised content end.
    fn place(
        &self,
        layout: &mut Layout,
        index: usize,
        start: u64,
    ) -> Result<(u64, u64), LinkError> {
        let mut position = start;
        let mut initialized_end = start;
        let mut fill = 0u8;
        for group in &self.sections[index].groups {
            let inputs = || {
                group
                    .members
                    .iter()
                    .map(|&(o, s)| &self.program.objects[o].sections[s])
            };
            let group_alignment = match group.name.as_slice() {
                b".idata$2" | b".idata$3" => 4,
                _ => inputs()
                    .map(|s| s.alignment())
                    .filter(|&a| a < 256)
                    .max()
                    .unwrap_or(1),
            };
            let mut skip_to =
                |position: &mut u64, boundary: u32, fill: u8| -> Result<(), LinkError> {
                    let next = align(*position, boundary);
                    if next != *position {
                        layout
                            .gaps
                            .push((word(*position)?, word(next - *position)?, fill));
                        *position = next;
                    }
                    Ok(())
                };
            skip_to(&mut position, group_alignment, fill)?;
            let group_start = position;
            let mut placed = Vec::new();
            for &(o, s) in &group.members {
                let input = &self.program.objects[o].sections[s];
                skip_to(&mut position, input.alignment(), fill)?;
                placed.push(Placed {
                    at: (o, s),
                    section: index,
                    rva: word(position)?,
                });
                position += u64::from(input.size);
                if input.characteristics & coff::CONTENT != coff::UNINITIALIZED {
                    initialized_end = position;
                }
                // Gaps in code are filled with breakpoints.
                fill = if input.characteristics & coff::CONTENT == coff::CODE {
                    0xCC
                } else {
                    0
                };
                word(position)?;
            }
            for one in placed {
                layout.places.insert(one.at, layout.placed.len());
                layout.placed.push(one);
            }
            layout.groups.insert(
                group.name.clone(),
                (word(group_start)?, word(position - group_start)?),
            );
        }
        Ok((position, initialized_end))
    }

    /// The address of a definition relative to the image base, or `None` for an absolute value.
    fn target(
        &self,
        layout: &Layout,
        definition: Definition,
    ) -> Result<Option<(u32, Option<usize>)>, u32> {
        match definition {
            Definition::Absolute(value) => Err(value),
            Definition::ImageBase => Ok(Some((0, None))),
            Definition::Section { at, value } => Ok(layout.places.get(&at).map(|&n| {
                let placed = &layout.placed[n];
                (placed.rva.wrapping_add(value), Some(placed.section))
            })),
        }
        .inspect(|found| {
            let Definition::Section { at, .. } = definition else {
                return;
            };
            let section = &self.program.objects[at.0].sections[at.1];
            if found.is_none() && section.size == 0 && !section.removed {
                unimplemented!("give an address to a symbol of a section that is not written");
            }
        })
    }

    /// Writes the content of every input section with its relocations applied, and returns the
    /// addresses that move with the image.
    fn contents(&self, layout: &Layout, image: &mut [u8]) -> Result<Vec<u32>, LinkError> {
        let mut moving = Vec::new();
        let offset_of = |section: usize, rva: u32| {
            let header = &layout.headers[section];
            (header.pointer + (rva - header.rva)) as usize
        };
        for &(rva, len, fill) in &layout.gaps {
            let section = layout
                .headers
                .iter()
                .position(|h| rva >= h.rva && rva - h.rva < h.raw_size);
            if let Some(section) = section {
                let header = &layout.headers[section];
                let len = len.min(header.raw_size - (rva - header.rva));
                let at = offset_of(section, rva);
                image[at..at + len as usize].fill(fill);
            }
        }
        for placed in &layout.placed {
            let (o, s) = placed.at;
            let object = &self.program.objects[o];
            let input = &object.sections[s];
            let fail = |reason| LinkError::Malformed {
                object: object.name.clone(),
                reason,
            };
            if input.characteristics & coff::CONTENT == coff::UNINITIALIZED {
                if !input.relocations.is_empty() {
                    return Err(fail("relocations in uninitialised data"));
                }
                continue;
            }
            let at = offset_of(placed.section, placed.rva);
            let mut data = input.data.clone();
            data.resize(input.size as usize, 0);
            for relocation in &input.relocations {
                let size = match relocation.kind {
                    coff::REL_ABSOLUTE => continue,
                    coff::REL_DIR32 | coff::REL_DIR32NB | coff::REL_REL32 | coff::REL_SECREL => 4,
                    coff::REL_SECTION => 2,
                    kind => {
                        return Err(LinkError::UnsupportedRelocation {
                            object: object.name.clone(),
                            kind,
                        })
                    }
                };
                let start = relocation.offset as usize;
                let field = start
                    .checked_add(size)
                    .and_then(|end| data.get_mut(start..end))
                    .ok_or_else(|| fail("relocation outside its section"))?;
                let definition = self.program.definition(o, relocation.symbol)?;
                let (value, section) = match self.target(layout, definition) {
                    Err(absolute) => (absolute, None),
                    Ok(Some((rva, section))) => (rva, section),
                    Ok(None) => return Err(fail("relocation against a discarded section")),
                };
                let absolute = matches!(definition, Definition::Absolute(_));
                let here = placed.rva + relocation.offset;
                let base = self.image_base;
                let add = match relocation.kind {
                    coff::REL_DIR32 if absolute => value,
                    coff::REL_DIR32 => {
                        moving.push(here);
                        base.wrapping_add(value)
                    }
                    coff::REL_DIR32NB => value,
                    coff::REL_REL32 => {
                        let next = base.wrapping_add(here).wrapping_add(4);
                        let to = if absolute {
                            value
                        } else {
                            base.wrapping_add(value)
                        };
                        to.wrapping_sub(next)
                    }
                    coff::REL_SECREL => section.map_or(value, |n| value - layout.headers[n].rva),
                    _ => section.map_or(0, |n| n as u32 + 1),
                };
                if size == 4 {
                    let old = u32::from_le_bytes([field[0], field[1], field[2], field[3]]);
                    field.copy_from_slice(&old.wrapping_add(add).to_le_bytes());
                } else {
                    let old = u16::from_le_bytes([field[0], field[1]]);
                    field.copy_from_slice(&old.wrapping_add(add as u16).to_le_bytes());
                }
            }
            image[at..at + data.len()].copy_from_slice(&data);
        }
        moving.sort_unstable();
        Ok(moving)
    }
}

/// The base relocation blocks: one per page, each padded to four bytes. With nothing to
/// relocate there is one empty block.
fn base_relocations(addresses: &[u32]) -> Vec<u8> {
    let mut bytes = Vec::new();
    let pages: Vec<&[u32]> = addresses
        .chunk_by(|a, b| a & !0xFFF == b & !0xFFF)
        .collect();
    let mut block = |page: u32, entries: &[u32]| {
        let size = 8 + (2 * entries.len()).next_multiple_of(4);
        let end = bytes.len() + size;
        bytes.extend_from_slice(&page.to_le_bytes());
        bytes.extend_from_slice(&(size as u32).to_le_bytes());
        for &address in entries {
            bytes.extend_from_slice(&(HIGH_LOW << 12 | (address & 0xFFF) as u16).to_le_bytes());
        }
        bytes.resize(end, 0);
    };
    if pages.is_empty() {
        block(0, &[]);
    }
    for entries in pages {
        block(entries[0] & !0xFFF, entries);
    }
    bytes
}

/// The record of the tools that made the objects, between the DOS program and the PE header.
/// Each tool is listed with its number of objects, the one seen last first.
fn tool_record(program: &Program) -> Vec<u8> {
    let mut tools: Vec<(u32, u32)> = Vec::new();
    for (n, object) in program.objects.iter().enumerate() {
        if program.linker_object == Some(n) {
            continue;
        }
        match tools.iter_mut().find(|(id, _)| *id == object.comp_id) {
            Some((_, count)) => *count += 1,
            None => tools.insert(0, (object.comp_id, 1)),
        }
    }
    let mut key = DOS_STUB.len() as u32;
    for (i, &byte) in DOS_STUB.iter().enumerate() {
        key = key.wrapping_add(u32::from(byte).rotate_left(i as u32));
    }
    for &(id, count) in &tools {
        key = key.wrapping_add(id.rotate_left(count));
    }
    let mut words = vec![u32::from_le_bytes(*b"DanS") ^ key, key, key, key];
    for &(id, count) in &tools {
        words.extend([id ^ key, count ^ key]);
    }
    words.extend([u32::from_le_bytes(*b"Rich"), key]);
    let mut bytes: Vec<u8> = words.iter().flat_map(|w| w.to_le_bytes()).collect();
    let size = (((key >> 5) % 3) as usize + tools.len()) * 8 + 0x20;
    bytes.resize(size, 0);
    bytes
}

fn put16(image: &mut [u8], at: usize, value: u16) {
    image[at..at + 2].copy_from_slice(&value.to_le_bytes());
}

fn put32(image: &mut [u8], at: usize, value: u32) {
    image[at..at + 4].copy_from_slice(&value.to_le_bytes());
}

pub(crate) fn write(
    program: &Program,
    options: &LinkOptions,
    sections: Vec<OutputSection>,
) -> Result<Vec<u8>, LinkError> {
    // Versions below 3.10 are not accepted for an x86 program; 4.0 is used instead.
    let subsystem_version = if options.subsystem_version
        < (Version {
            major: 3,
            minor: 10,
        }) {
        Version { major: 4, minor: 0 }
    } else {
        options.subsystem_version
    };
    // Windows 95 loads programs for it fastest when file and memory pages line up.
    let paged = subsystem_version.major == 4 && subsystem_version.minor <= 10;
    let image_base = word(align(u64::from(options.base_address), 0x1_0000))?;
    let builder = Builder {
        program,
        options,
        sections,
        file_alignment: if paged { 0x1000 } else { 0x200 },
        image_base,
    };

    let tools = tool_record(program);
    let pe_offset = DOS_STUB.len() + tools.len();
    let mut layout = builder.layout(pe_offset)?;
    let mut image = vec![0; layout.file_size as usize];
    let moving = builder.contents(&layout, &mut image)?;
    let relocations = options.dll.then(|| base_relocations(&moving));
    if let Some(blocks) = &relocations {
        layout.fit_relocations(word(blocks.len() as u64)?, builder.file_alignment);
        image.resize(layout.file_size as usize, 0);
    }

    let mut directories = [(0u32, 0u32); DIRECTORIES];
    if let Some(&at) = layout.groups.get(b".edata".as_slice()) {
        directories[EXPORTS] = at;
    }
    if let Some(&(rva, size)) = layout.groups.get(b".idata$2".as_slice()) {
        // The size counts the empty descriptor that ends the table.
        directories[IMPORTS] = (rva, size + IMPORT_DESCRIPTOR);
    }
    if let Some(&at) = layout.groups.get(b".idata$5".as_slice()) {
        directories[IMPORT_ADDRESSES] = at;
    }
    let mut names: Vec<(&[u8], u32)> = builder
        .sections
        .iter()
        .map(|s| (s.name.as_slice(), s.characteristics))
        .collect();
    for (section, header) in builder.sections.iter().zip(&layout.headers) {
        if section.name == b".rsrc" {
            directories[RESOURCES] = (header.rva, header.virtual_size);
        }
    }
    if let Some(blocks) = relocations {
        names.push((
            b".reloc",
            coff::INITIALIZED | coff::READ | coff::DISCARDABLE,
        ));
        if let Some(header) = layout.headers.last() {
            let at = header.pointer as usize;
            image[at..at + blocks.len()].copy_from_slice(&blocks);
            directories[BASE_RELOCATIONS] = (header.rva, blocks.len() as u32);
        }
    }

    let entry = program.globals.get(&program.entry).copied();
    let entry = match entry.map(|d| builder.target(&layout, d)) {
        Some(Ok(Some((rva, _)))) => rva,
        _ => return Err(LinkError::MissingEntry(options.entry.clone())),
    };

    image[..DOS_STUB.len()].copy_from_slice(&DOS_STUB);
    put32(&mut image, 0x3C, pe_offset as u32);
    image[DOS_STUB.len()..pe_offset].copy_from_slice(&tools);

    image[pe_offset..pe_offset + 4].copy_from_slice(b"PE\0\0");
    let file = pe_offset + 4;
    let count = u16::try_from(names.len()).map_err(|_| LinkError::OutputTooLarge)?;
    put16(&mut image, file, coff::MACHINE_I386);
    put16(&mut image, file + 2, count);
    put32(&mut image, file + 4, options.timestamp);
    put16(&mut image, file + 16, OPTIONAL_HEADER as u16);
    // Executable, 32-bit, without line numbers or symbols; a DLL, or else fixed at its base.
    put16(
        &mut image,
        file + 18,
        if options.dll { 0x210E } else { 0x010F },
    );

    let optional = file + FILE_HEADER;
    put16(&mut image, optional, 0x10B);
    image[optional + 2] = 6;
    for (offset, value) in [
        (4, layout.size_of_code),
        (8, layout.size_of_initialized),
        (12, layout.size_of_uninitialized),
        (16, entry),
        (20, layout.base_of_code),
        (24, layout.base_of_data),
        (28, image_base),
        (32, SECTION_ALIGNMENT),
        (36, builder.file_alignment),
        (56, layout.size_of_image),
        (60, layout.size_of_headers),
        (72, 0x10_0000),
        (76, 0x1000),
        (80, 0x10_0000),
        (84, 0x1000),
        (92, DIRECTORIES as u32),
    ] {
        put32(&mut image, optional + offset, value);
    }
    put16(&mut image, optional + 40, 4);
    put16(&mut image, optional + 44, options.version.major);
    put16(&mut image, optional + 46, options.version.minor);
    put16(&mut image, optional + 48, subsystem_version.major);
    put16(&mut image, optional + 50, subsystem_version.minor);
    let subsystem = match options.subsystem {
        Subsystem::Windows => 2,
        Subsystem::Console => 3,
    };
    put16(&mut image, optional + 68, subsystem);
    // Programs for Windows 5.0 and later are marked aware of terminal servers.
    if !options.dll && subsystem_version.major >= 5 {
        put16(&mut image, optional + 70, 0x8000);
    }
    for (i, &(rva, size)) in directories.iter().enumerate() {
        put32(&mut image, optional + 96 + 8 * i, rva);
        put32(&mut image, optional + 100 + 8 * i, size);
    }

    for (i, (&(name, flags), header)) in names.iter().zip(&layout.headers).enumerate() {
        let at = optional + OPTIONAL_HEADER + SECTION_HEADER * i;
        let len = name.len().min(8);
        image[at..at + len].copy_from_slice(&name[..len]);
        put32(&mut image, at + 8, header.virtual_size);
        put32(&mut image, at + 12, header.rva);
        put32(&mut image, at + 16, header.raw_size);
        put32(&mut image, at + 20, header.pointer);
        put32(&mut image, at + 36, flags);
    }
    for section in &builder.sections {
        if section.name == b".tls" {
            unimplemented!("fill the thread local storage directory");
        }
        if section.name == b".pdata" {
            unimplemented!("fill the exception directory");
        }
    }
    for name in [&b"__tls_used"[..], b"__load_config_used"] {
        if program.globals.contains_key(name) {
            unimplemented!(
                "fill the directory described by {}",
                crate::resolve::text(name)
            );
        }
    }
    Ok(image)
}
