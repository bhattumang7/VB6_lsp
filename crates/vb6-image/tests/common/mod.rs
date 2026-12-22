//! A sink that records what it is asked to do.
#![allow(dead_code)]

use vb6_image::*;
use vb6_object::{Anchor, ObjectBuilder, ObjectError, SectionFlags, SectionId};

pub const BSS: usize = usize::MAX;

/// A place as (section number in creation order, offset).
pub type At = (usize, u32);

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Event {
    Section(u32),
    Data(usize, Vec<u8>),
    Fixup(At, At, u32),
    Import(At, Option<String>, String, u32),
    SymbolFixup(At, String, u32),
    Define(String, At),
    Unique(At),
    ImportSymbol(String, Option<String>, String),
    Reserve(u32),
    Resource(String, Vec<u8>),
}

#[derive(Default)]
pub struct Recorder {
    ids: Vec<SectionId>,
    mint: ObjectBuilder,
    reserved: u32,
    pub events: Vec<Event>,
}

impl Recorder {
    /// A section made before the events of interest.
    pub fn existing(&mut self) -> SectionId {
        let id = self.mint.add_section(SectionFlags(1));
        self.ids.push(id);
        id
    }

    fn at(&self, at: Anchor) -> At {
        let section = if at.section == SectionId::UNINITIALIZED {
            BSS
        } else {
            self.ids.iter().position(|&id| id == at.section).expect("unknown section")
        };
        (section, at.offset)
    }

    fn number(&self, id: SectionId) -> usize {
        self.at(Anchor { section: id, offset: 0 }).0
    }
}

impl ImageSink for Recorder {
    fn add_section(&mut self, flags: u32) -> SectionId {
        self.events.push(Event::Section(flags));
        self.existing()
    }
    fn set_data(&mut self, section: SectionId, data: &[u8]) -> Result<(), ObjectError> {
        let section = self.number(section);
        self.events.push(Event::Data(section, data.to_vec()));
        Ok(())
    }
    fn add_fixup(&mut self, at: Anchor, target: Anchor, flags: u32) -> Result<(), ObjectError> {
        let event = Event::Fixup(self.at(at), self.at(target), flags);
        self.events.push(event);
        Ok(())
    }
    fn add_import_fixup(&mut self, at: Anchor, dll: Option<&str>, name: &str, flags: u32) -> Result<(), ObjectError> {
        let event = Event::Import(self.at(at), dll.map(String::from), name.into(), flags);
        self.events.push(event);
        Ok(())
    }
    fn add_symbol_fixup(&mut self, at: Anchor, name: &str, flags: u32) -> Result<(), ObjectError> {
        let event = Event::SymbolFixup(self.at(at), name.into(), flags);
        self.events.push(event);
        Ok(())
    }
    fn define_symbol(&mut self, name: &str, at: Anchor) -> Result<(), ObjectError> {
        let event = Event::Define(name.into(), self.at(at));
        self.events.push(event);
        Ok(())
    }
    fn define_unique_symbol(&mut self, at: Anchor) -> Result<(), ObjectError> {
        let event = Event::Unique(self.at(at));
        self.events.push(event);
        Ok(())
    }
    fn define_import_symbol(&mut self, symbol: &str, dll: Option<&str>, name: &str) -> Result<(), ObjectError> {
        self.events.push(Event::ImportSymbol(symbol.into(), dll.map(String::from), name.into()));
        Ok(())
    }
    fn add_type_resource(&mut self, kind: &str, data: &[u8]) -> Result<(), ObjectError> {
        self.events.push(Event::Resource(kind.into(), data.to_vec()));
        Ok(())
    }
    fn reserve_uninitialized(&mut self, size: u32) -> u32 {
        self.events.push(Event::Reserve(size));
        let offset = self.reserved;
        self.reserved += (size + 3) & !3;
        offset
    }
}

pub fn record(name: &str, body: Body) -> Record {
    Record { name: Some(name.into()), body }
}

pub fn copy(name: &str, len: usize) -> Record {
    record(name, Body::Copy { kind: CopyKind::Type1, data: vec![0; len] })
}

pub fn to(arena: ArenaId, record: usize, offset: u32) -> Ref {
    Ref { arena, record, offset }
}

/// Arena 0 is emitted (section 0); arena 1 (section 1) holds four 8-byte records to point at, at
/// offsets 0, 8, 16 and 24.
pub fn two_arenas(sink: &mut Recorder, records: Vec<Record>) -> (Arenas, ArenaId, ArenaId) {
    let mut arenas = Arenas::default();
    let section = sink.existing();
    let first = arenas.push(TypeArena { section, records });
    let section = sink.existing();
    let records = (0..4).map(|i| copy(&format!("t{i}"), 8)).collect();
    let second = arenas.push(TypeArena { section, records });
    (arenas, first, second)
}

pub const TARGETS: ArenaId = ArenaId(1);

/// Emits one record with the four targets of [`two_arenas`] available.
pub fn emit(native: bool, records: Vec<Record>) -> (Vec<u8>, Vec<Event>) {
    let mut sink = Recorder::default();
    let (arenas, first, _) = two_arenas(&mut sink, records);
    let out = Emitter::new(native).emit_arena(&mut sink, &arenas, first).unwrap();
    (out, sink.events)
}

pub fn emit_error(native: bool, record: Record) -> String {
    let mut sink = Recorder::default();
    let (arenas, first, _) = two_arenas(&mut sink, vec![record]);
    Emitter::new(native).emit_arena(&mut sink, &arenas, first).unwrap_err().to_string()
}

pub fn numbered(len: usize) -> Vec<u8> {
    (1..=len).map(|i| i as u8).collect()
}

pub fn define(name: &str, section: usize, offset: u32) -> Event {
    Event::Define(name.into(), (section, offset))
}

pub fn fixup(at: u32, target: At) -> Event {
    Event::Fixup((0, at), target, 0x12)
}
