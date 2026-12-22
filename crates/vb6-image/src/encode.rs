//! Turning records into section bytes and fixups.

use vb6_object::{Anchor, SectionId};

use crate::arena::{Body, CopyKind, Declare, Parameters, ProcCode};
use crate::{elements, stubs, type_table, ArenaId, Arenas, ImageError, ImageSink, Record, Ref};

pub(crate) const ADDRESS: u32 = 0x12;
const RELATIVE: u32 = 0x11;
/// The longest symbol name of a record.
const SYMBOL_LIMIT: usize = 127;

/// A record listed in the program's external table.
#[derive(Debug)]
pub(crate) struct External {
    pub(crate) kind: u32,
    pub(crate) record: Ref,
    /// The record's cache in uninitialised storage.
    cache: Option<u32>,
}

/// Writes the tables of one program.
#[derive(Debug)]
pub struct Emitter {
    pub(crate) native: bool,
    /// In the order the records were met.
    pub(crate) externals: Vec<External>,
}

pub(crate) fn uninitialized(offset: u32) -> Anchor {
    Anchor { section: SectionId::UNINITIALIZED, offset }
}

pub(crate) fn at(section: SectionId, offset: u32) -> Anchor {
    Anchor { section, offset }
}

/// Where a pointer leads in the object file.
pub(crate) fn target(arenas: &Arenas, to: Ref, native: bool) -> Result<Anchor, ImageError> {
    let section = arenas.arena(to.arena)?.section;
    Ok(at(section, crate::layout::offset_of(arenas, to, native)?))
}

pub(crate) fn define(sink: &mut dyn ImageSink, name: Option<&str>, place: Anchor) -> Result<(), ImageError> {
    match name {
        Some(name) => {
            let name: String = name.chars().take(SYMBOL_LIMIT).collect();
            sink.define_symbol(&name, place)?;
        }
        None => sink.define_unique_symbol(place)?,
    }
    Ok(())
}

fn need(data: &[u8], len: usize) -> Result<(), ImageError> {
    if data.len() < len {
        return Err(ImageError::Record("record data is too short for its type"));
    }
    Ok(())
}

/// Puts `bytes` in a section of their own, with a pointer to it at `from`.
pub(crate) fn pointer_array(
    sink: &mut dyn ImageSink,
    from: Anchor,
    bytes: &[u8],
    links: &[(u32, Anchor)],
) -> Result<(), ImageError> {
    let section = sink.add_section(1);
    sink.set_data(section, bytes)?;
    for &(index, to) in links {
        sink.add_fixup(at(section, 4 * index), to, ADDRESS)?;
    }
    sink.add_fixup(from, at(section, 0), ADDRESS)?;
    Ok(())
}

impl Emitter {
    pub fn new(native: bool) -> Self {
        Emitter { native, externals: Vec::new() }
    }

    pub(crate) fn link(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        from: Anchor,
        to: Option<Ref>,
    ) -> Result<(), ImageError> {
        if let Some(to) = to {
            sink.add_fixup(from, target(arenas, to, self.native)?, ADDRESS)?;
        }
        Ok(())
    }

    /// Produces the content of an arena's section, reporting everything else to `sink`. The
    /// content itself is left to the caller to set.
    pub fn emit_arena(
        &mut self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        id: ArenaId,
    ) -> Result<Vec<u8>, ImageError> {
        let arena = arenas.arena(id)?;
        let mut out = Vec::new();
        for (index, record) in arena.records.iter().enumerate() {
            let here = Ref { arena: id, record: index, offset: 0 };
            self.emit_record(sink, arenas, record, here, arena.section, &mut out)?;
        }
        Ok(out)
    }

    fn emit_record(
        &mut self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        record: &Record,
        here: Ref,
        section: SectionId,
        out: &mut Vec<u8>,
    ) -> Result<(), ImageError> {
        let start = out.len();
        let off = start as u32;
        // Where the record's own symbol goes, if it has one.
        let mut symbol = Some(off);
        match &record.body {
            Body::ObjectTable(table) => self.emit_object_table(sink, arenas, table, section, out)?,
            Body::ProjectInfo(info) => self.emit_project_info(sink, arenas, info, section, out)?,
            Body::PrivateObject(object) => self.emit_private_object(sink, arenas, object, section, out)?,
            Body::ObjectInfo(info) => self.emit_object_info(sink, arenas, info, here, section, out)?,
            Body::Accessors(accessors) => {
                self.emit_accessors(sink, arenas, accessors, section, out)?;
            }
            Body::Copy { kind, data } => {
                out.extend_from_slice(data);
                if matches!(kind, CopyKind::Type11 | CopyKind::Type12) {
                    symbol = Some(off + 4);
                }
            }
            Body::Type5 { data, links } => {
                need(data, 16)?;
                out.extend_from_slice(data);
                for (i, link) in (1u32..).zip(links) {
                    self.link(sink, arenas, at(section, off + 4 * i), *link)?;
                }
                out[start + 4..start + 16].fill(0);
            }
            Body::Type6 { data, link } => {
                need(data, 8)?;
                out.extend_from_slice(data);
                self.link(sink, arenas, at(section, off), *link)?;
                let cache = self.cache(sink, 6, here, at(section, off + 4))?;
                define(sink, record.name.as_deref(), uninitialized(cache))?;
                out[start..start + 8].fill(0);
                symbol = None;
            }
            Body::Declare(Declare::Static { dll, function }) => {
                let name = record
                    .name
                    .as_deref()
                    .ok_or(ImageError::Record("a linked Declare needs its registered name"))?;
                let name: String = name.chars().take(SYMBOL_LIMIT).collect();
                let mut slot = String::from("@");
                slot.extend(name.chars().skip(1));
                sink.define_import_symbol(&name, dll.as_deref(), function)?;
                sink.define_import_symbol(&slot, dll.as_deref(), function)?;
                symbol = None;
            }
            Body::Declare(Declare::Dynamic { data, library, function }) => {
                self.emit_declare(sink, arenas, data, (*library, *function), here, section, out)?;
            }
            Body::Type9 { data, links } => {
                need(data, 12)?;
                out.extend_from_slice(data);
                self.link(sink, arenas, at(section, off + 4), links[1])?;
                self.link(sink, arenas, at(section, off), links[0])?;
                storage_word(sink, at(section, off + 8))?;
            }
            Body::Type10 { data, links } => {
                need(data, 0x1C)?;
                out.extend_from_slice(data);
                for (field, link) in [0, 0x10, 0x14].into_iter().zip(links) {
                    self.link(sink, arenas, at(section, off + field), *link)?;
                }
                storage_word(sink, at(section, off + 0x18))?;
            }
            Body::TypeTable(table) => {
                out.extend_from_slice(&table.data);
                type_table::link(self, sink, arenas, section, out, start, &table.links, 0)?;
            }
            Body::Parameters(parameters) => {
                self.emit_parameters(sink, arenas, parameters, section, out)?;
            }
            Body::ProcStub { proc, .. } => {
                if self.native {
                    symbol = None;
                } else {
                    out.extend_from_slice(&stubs::PROC);
                    descriptor_fixup(sink, at(section, off + stubs::PROC_DESCRIPTOR), *proc)?;
                    sink.add_import_fixup(at(section, off + stubs::PROC_ENGINE), None, "ProcCallEngine", ADDRESS)?;
                }
            }
            Body::MethodStub { proc, slot, .. } => {
                if self.native {
                    let name = record
                        .name
                        .as_deref()
                        .ok_or(ImageError::Record("a compiled method needs its registered name"))?;
                    let name: String = name.chars().take(SYMBOL_LIMIT).collect();
                    out.extend_from_slice(&stubs::METHOD_JUMP);
                    let field = start + stubs::JUMP_SLOT;
                    out[field..field + 2].copy_from_slice(&slot.wrapping_sub(1).to_le_bytes());
                    sink.add_symbol_fixup(at(section, off + stubs::JUMP_TARGET), &name, RELATIVE)?;
                    symbol = None;
                } else {
                    out.extend_from_slice(&stubs::METHOD);
                    let field = start + stubs::METHOD_SLOT;
                    out[field..field + 2].copy_from_slice(&slot.to_le_bytes());
                    descriptor_fixup(sink, at(section, off + stubs::METHOD_DESCRIPTOR), *proc)?;
                    sink.add_import_fixup(at(section, off + stubs::METHOD_ENGINE), None, "MethCallEngine", ADDRESS)?;
                }
            }
            Body::Type21 { data, links, native_name } => {
                need(data, 0x14)?;
                out.extend_from_slice(data);
                self.link(sink, arenas, at(section, off), links[0])?;
                self.link(sink, arenas, at(section, off + 4), links[1])?;
                let name = if self.native { native_name } else { &record.name };
                let cache = self.cache(sink, 0x15, here, at(section, off + 0x10))?;
                define(sink, name.as_deref(), uninitialized(cache))?;
                symbol = None;
            }
            Body::Unemitted { kind, .. } => {
                if !matches!(kind, 14 | 16 | 22..=126) {
                    return Err(ImageError::Record("this record type has content"));
                }
            }
        }
        if let Some(offset) = symbol {
            define(sink, record.name.as_deref(), at(section, offset))?;
        }
        Ok(())
    }

    /// Points `from` at the record's cache word, shared by every use of the record, and lists
    /// the record as external the first time. Returns the word's offset.
    pub(crate) fn cache(
        &mut self,
        sink: &mut dyn ImageSink,
        kind: u32,
        record: Ref,
        from: Anchor,
    ) -> Result<u32, ImageError> {
        let known = self.externals.iter().rev().find(|e| e.record == record);
        let (cache, new) = match known.and_then(|e| e.cache) {
            Some(cache) => (cache, false),
            None => (sink.reserve_uninitialized(4), true),
        };
        sink.add_fixup(from, uninitialized(cache), ADDRESS)?;
        if new {
            self.externals.push(External { kind, record, cache: Some(cache) });
        }
        Ok(cache)
    }

    #[allow(clippy::too_many_arguments)]
    fn emit_declare(
        &mut self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        data: &[u8],
        links: (Option<Ref>, Option<Ref>),
        here: Ref,
        section: SectionId,
        out: &mut Vec<u8>,
    ) -> Result<(), ImageError> {
        const STUB: usize = 0x18;
        need(data, STUB + stubs::DECLARE.len())?;
        if data[0x0A] & 1 != 0 {
            return Err(ImageError::Record("a linked Declare has no stub"));
        }
        let start = out.len();
        let off = start as u32;
        self.externals.push(External { kind: 7, record: here, cache: None });
        out.extend_from_slice(data);
        // The record is marked as bound to its stub.
        out[start + 0x0A] |= 4;
        out[start + STUB..start + STUB + stubs::DECLARE.len()].copy_from_slice(&stubs::DECLARE);
        self.link(sink, arenas, at(section, off), links.0)?;
        self.link(sink, arenas, at(section, off + 4), links.1)?;
        let cache = sink.reserve_uninitialized(0x0C);
        sink.add_fixup(at(section, off + 0x0C), uninitialized(cache), ADDRESS)?;
        let stub = off + STUB as u32;
        sink.add_fixup(at(section, stub + stubs::DECLARE_RECORD), at(section, off), ADDRESS)?;
        sink.add_fixup(at(section, stub + stubs::DECLARE_CACHE), uninitialized(cache + 8), ADDRESS)?;
        sink.add_import_fixup(at(section, stub + stubs::DECLARE_BINDER), None, "DllFunctionCall", ADDRESS)?;
        out[start..start + 8].fill(0);
        out[start + 0x0C..start + 0x10].fill(0);
        Ok(())
    }

    fn emit_parameters(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        parameters: &Parameters,
        section: SectionId,
        out: &mut Vec<u8>,
    ) -> Result<(), ImageError> {
        let off = out.len() as u32;
        let (elements, end) = parameters.elements()?;
        out.extend_from_slice(&parameters.data[..end]);
        self.link(sink, arenas, at(section, off + 4), parameters.link_04)?;
        self.link_array(sink, arenas, at(section, off + 8), &parameters.array)?;
        self.link(sink, arenas, at(section, off + 0x14), parameters.link_14)?;
        self.link(sink, arenas, at(section, off + 0x18), parameters.link_18)?;
        self.link_elements(sink, arenas, section, off, &elements, &parameters.element_links)
    }

    /// A pointer array of record pointers in a section of its own.
    pub(crate) fn link_array(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        from: Anchor,
        items: &[Option<Ref>],
    ) -> Result<(), ImageError> {
        let mut links = Vec::new();
        for (index, to) in (0u32..).zip(items) {
            if let Some(to) = to {
                links.push((index, target(arenas, *to, self.native)?));
            }
        }
        pointer_array(sink, from, &vec![0; 4 * items.len()], &links)
    }
}

impl Parameters {
    pub(crate) fn elements(&self) -> Result<(Vec<elements::Element>, usize), ImageError> {
        let count = self
            .data
            .get(..4)
            .map(|b| u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
            .ok_or(ImageError::Record("record data is too short for its type"))?;
        if count as usize != self.array.len() {
            return Err(ImageError::Record("parameter count and pointer array differ"));
        }
        elements::walk(&self.data, 0x1E, self.array.len())
    }
}

/// Points `from` at a new word of uninitialised storage.
fn storage_word(sink: &mut dyn ImageSink, from: Anchor) -> Result<(), ImageError> {
    let word = sink.reserve_uninitialized(4);
    sink.add_fixup(from, uninitialized(word), ADDRESS)?;
    Ok(())
}

fn descriptor_fixup(sink: &mut dyn ImageSink, from: Anchor, proc: ProcCode) -> Result<(), ImageError> {
    sink.add_fixup(from, at(proc.section, u32::from(proc.code_len)), ADDRESS)?;
    Ok(())
}
