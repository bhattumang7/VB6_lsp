//! Reading 32-bit COFF objects.

use crate::LinkError;

pub(crate) const MACHINE_I386: u16 = 0x14C;

pub(crate) const CODE: u32 = 0x20;
pub(crate) const INITIALIZED: u32 = 0x40;
pub(crate) const UNINITIALIZED: u32 = 0x80;
pub(crate) const CONTENT: u32 = 0x1E0;
pub(crate) const INFO: u32 = 0x200;
pub(crate) const REMOVE: u32 = 0x800;
pub(crate) const COMDAT: u32 = 0x1000;
pub(crate) const EXTENDED_RELOCATIONS: u32 = 0x0100_0000;
pub(crate) const NOT_PAGED: u32 = 0x0800_0000;
pub(crate) const DISCARDABLE: u32 = 0x0200_0000;
pub(crate) const EXECUTE: u32 = 0x2000_0000;
pub(crate) const READ: u32 = 0x4000_0000;
pub(crate) const WRITE: u32 = 0x8000_0000;
const NO_PADDING: u32 = 0x8;

pub(crate) const REL_ABSOLUTE: u16 = 0;
pub(crate) const REL_DIR32: u16 = 6;
pub(crate) const REL_DIR32NB: u16 = 7;
pub(crate) const REL_SECTION: u16 = 0xA;
pub(crate) const REL_SECREL: u16 = 0xB;
pub(crate) const REL_REL32: u16 = 0x14;

pub(crate) const CLASS_EXTERNAL: u8 = 2;
pub(crate) const CLASS_STATIC: u8 = 3;
pub(crate) const CLASS_WEAK_EXTERNAL: u8 = 105;

// How a weak external may be resolved.
pub(crate) const WEAK_NO_LIBRARY: u32 = 1;
pub(crate) const WEAK_LIBRARY: u32 = 2;
pub(crate) const WEAK_ALIAS: u32 = 3;

pub(crate) const UNDEFINED_SECTION: i32 = 0;
pub(crate) const ABSOLUTE_SECTION: i32 = -1;

pub(crate) const SELECT_NO_DUPLICATES: u8 = 1;
pub(crate) const SELECT_ANY: u8 = 2;
pub(crate) const SELECT_SAME_SIZE: u8 = 3;
pub(crate) const SELECT_EXACT_MATCH: u8 = 4;
pub(crate) const SELECT_ASSOCIATIVE: u8 = 5;
pub(crate) const SELECT_LARGEST: u8 = 6;

#[derive(Debug, Clone, Copy)]
pub(crate) struct Relocation {
    pub(crate) offset: u32,
    pub(crate) symbol: usize,
    pub(crate) kind: u16,
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct Comdat {
    pub(crate) selection: u8,
    /// The section an associative one goes with.
    pub(crate) parent: usize,
}

#[derive(Debug, Clone)]
pub(crate) struct Section {
    pub(crate) name: Vec<u8>,
    pub(crate) characteristics: u32,
    /// Empty for uninitialised data.
    pub(crate) data: Vec<u8>,
    pub(crate) size: u32,
    pub(crate) relocations: Vec<Relocation>,
    pub(crate) comdat: Option<Comdat>,
    /// Not part of the image.
    pub(crate) removed: bool,
}

impl Section {
    /// The alignment the section asks for.
    pub(crate) fn alignment(&self) -> u32 {
        if self.characteristics & NO_PADDING != 0 {
            return 1;
        }
        match (self.characteristics >> 20) & 0xF {
            0 => 16,
            15 => 1,
            power => 1 << (power - 1),
        }
    }
}

#[derive(Debug, Clone)]
pub(crate) struct Symbol {
    pub(crate) name: Vec<u8>,
    pub(crate) value: u32,
    /// One based; zero is undefined, -1 absolute.
    pub(crate) section: i32,
    pub(crate) class: u8,
    /// Of a weak external with its one auxiliary record: the symbol that stands in for it
    /// and how it is searched for.
    pub(crate) weak: Option<(usize, u32)>,
}

#[derive(Debug, Clone, Default)]
pub(crate) struct Object {
    pub(crate) name: String,
    pub(crate) sections: Vec<Section>,
    /// By symbol table index; `None` for auxiliary records.
    pub(crate) symbols: Vec<Option<Symbol>>,
    pub(crate) comp_id: u32,
}

struct Reader<'a> {
    name: &'a str,
    data: &'a [u8],
}

impl<'a> Reader<'a> {
    fn fail(&self, reason: &'static str) -> LinkError {
        LinkError::Malformed {
            object: self.name.to_string(),
            reason,
        }
    }

    fn bytes(&self, at: usize, len: usize) -> Result<&'a [u8], LinkError> {
        at.checked_add(len)
            .and_then(|end| self.data.get(at..end))
            .ok_or_else(|| self.fail("truncated"))
    }

    fn u16(&self, at: usize) -> Result<u16, LinkError> {
        let b = self.bytes(at, 2)?;
        Ok(u16::from_le_bytes([b[0], b[1]]))
    }

    fn u32(&self, at: usize) -> Result<u32, LinkError> {
        let b = self.bytes(at, 4)?;
        Ok(u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
    }

    /// The name at `offset` of the string table.
    fn string(&self, table: usize, offset: usize) -> Result<Vec<u8>, LinkError> {
        let rest = self
            .data
            .get(table.saturating_add(offset)..)
            .ok_or_else(|| self.fail("bad name offset"))?;
        let end = rest
            .iter()
            .position(|&b| b == 0)
            .ok_or_else(|| self.fail("unterminated name"))?;
        Ok(rest[..end].to_vec())
    }
}

fn trimmed(field: &[u8]) -> Vec<u8> {
    field.iter().copied().take_while(|&b| b != 0).collect()
}

pub(crate) fn parse(name: &str, data: &[u8]) -> Result<Object, LinkError> {
    let r = Reader { name, data };
    if r.u16(0)? == 0 && r.u16(2)? == 0xFFFF {
        unimplemented!("read a short import object or an extended object header");
    }
    if r.u16(0)? != MACHINE_I386 {
        return Err(r.fail("not an i386 object"));
    }
    let section_count = usize::from(r.u16(2)?);
    let symbol_table = r.u32(8)? as usize;
    let symbol_count = r.u32(12)? as usize;
    let optional = usize::from(r.u16(16)?);
    let strings = symbol_count
        .checked_mul(18)
        .and_then(|n| n.checked_add(symbol_table))
        .ok_or_else(|| r.fail("truncated"))?;
    if symbol_count > 0 {
        r.bytes(symbol_table, strings - symbol_table)?;
    }

    let mut sections = Vec::with_capacity(section_count);
    for i in 0..section_count {
        let at = 20 + optional + 40 * i;
        let header = r.bytes(at, 40)?;
        let mut section_name = trimmed(&header[..8]);
        if section_name.first() == Some(&b'/') {
            let offset = std::str::from_utf8(&section_name[1..])
                .ok()
                .and_then(|s| s.parse().ok())
                .ok_or_else(|| r.fail("bad section name"))?;
            section_name = r.string(strings, offset)?;
        }
        let size = r.u32(at + 16)?;
        let pointer = r.u32(at + 20)? as usize;
        let relocation_pointer = r.u32(at + 24)? as usize;
        let mut count = usize::from(r.u16(at + 32)?);
        let characteristics = r.u32(at + 36)?;
        let content = if characteristics & UNINITIALIZED != 0 || pointer == 0 {
            if characteristics & UNINITIALIZED == 0 && size != 0 {
                return Err(r.fail("section without data"));
            }
            Vec::new()
        } else {
            r.bytes(pointer, size as usize)?.to_vec()
        };
        let mut first = 0;
        if characteristics & EXTENDED_RELOCATIONS != 0 && count == 0xFFFF {
            count = r.u32(relocation_pointer)? as usize;
            first = 1;
        }
        let mut relocations = Vec::new();
        if count > first {
            r.bytes(
                relocation_pointer,
                count.checked_mul(10).ok_or_else(|| r.fail("truncated"))?,
            )?;
            for n in first..count {
                let at = relocation_pointer + 10 * n;
                relocations.push(Relocation {
                    offset: r.u32(at)?,
                    symbol: r.u32(at + 4)? as usize,
                    kind: r.u16(at + 8)?,
                });
            }
        }
        sections.push(Section {
            name: section_name,
            characteristics,
            data: content,
            size,
            relocations,
            comdat: None,
            removed: characteristics & REMOVE != 0,
        });
    }

    let mut object = Object {
        name: name.to_string(),
        sections,
        symbols: Vec::new(),
        comp_id: 0,
    };
    let mut index = 0;
    while index < symbol_count {
        let at = symbol_table + 18 * index;
        let record = r.bytes(at, 18)?;
        let symbol_name = if record[..4] == [0; 4] {
            r.string(strings, r.u32(at + 4)? as usize)?
        } else {
            trimmed(&record[..8])
        };
        let value = r.u32(at + 8)?;
        let section = i32::from(r.u16(at + 12)? as i16);
        let class = record[16];
        let auxiliaries = usize::from(record[17]);
        if section > 0 && section as usize > section_count {
            return Err(r.fail("bad section number"));
        }
        let mut weak = None;
        if class == CLASS_WEAK_EXTERNAL {
            if section != UNDEFINED_SECTION || value != 0 {
                unimplemented!("a weak external that has a section or a size");
            }
            if auxiliaries == 1 {
                weak = Some((r.u32(at + 18)? as usize, r.u32(at + 22)?));
            }
        }
        if class == CLASS_EXTERNAL && section == UNDEFINED_SECTION && value != 0 {
            unimplemented!("allocate common symbols");
        }
        if symbol_name == b"@comp.id" && section == ABSOLUTE_SECTION && class == CLASS_STATIC {
            object.comp_id = value;
        }
        // The section symbol of a COMDAT section carries its selection.
        if class == CLASS_STATIC && section > 0 && value == 0 && auxiliaries > 0 {
            let target = &mut object.sections[section as usize - 1];
            if target.characteristics & COMDAT != 0
                && target.comdat.is_none()
                && target.name == symbol_name
            {
                let aux = at + 18;
                let parent = usize::from(r.u16(aux + 12)?);
                let selection = r.bytes(aux + 14, 1)?[0];
                if !(SELECT_NO_DUPLICATES..=SELECT_LARGEST).contains(&selection) {
                    return Err(r.fail("bad COMDAT selection"));
                }
                if selection == SELECT_ASSOCIATIVE && (parent == 0 || parent > section_count) {
                    return Err(r.fail("bad associated section"));
                }
                target.comdat = Some(Comdat {
                    selection,
                    parent: parent.saturating_sub(1),
                });
            }
        }
        object.symbols.push(Some(Symbol {
            name: symbol_name,
            value,
            section,
            class,
            weak,
        }));
        for _ in 0..auxiliaries {
            object.symbols.push(None);
        }
        index += 1 + auxiliaries;
    }
    if index != symbol_count {
        return Err(r.fail("truncated symbol table"));
    }
    for section in &object.sections {
        if section.characteristics & COMDAT != 0 && section.comdat.is_none() {
            return Err(r.fail("COMDAT section without a selection"));
        }
        for relocation in &section.relocations {
            if object
                .symbols
                .get(relocation.symbol)
                .and_then(Option::as_ref)
                .is_none()
            {
                return Err(r.fail("relocation against a missing symbol"));
            }
        }
    }
    Ok(object)
}
