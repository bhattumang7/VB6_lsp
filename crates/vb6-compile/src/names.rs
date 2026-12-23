//! The names a project places in the program, each stored once.

use std::collections::HashMap;

use vb6_image::{ArenaId, Arenas, Body, CopyKind, Record, Ref};

/// The name records of a project.
#[derive(Debug)]
pub struct NameRecords {
    arena: ArenaId,
    kind: CopyKind,
    records: HashMap<Vec<u8>, usize>,
}

impl NameRecords {
    /// `arena` is the one holding the object table.
    pub fn new(arena: ArenaId) -> Self {
        NameRecords { arena, kind: CopyKind::Type2, records: HashMap::new() }
    }

    /// The records of a project's descriptive texts, which are laid out and shared like names
    /// but kept apart from them. `arena` is the one holding the project information.
    pub fn texts(arena: ArenaId) -> Self {
        NameRecords { arena, kind: CopyKind::Type8, records: HashMap::new() }
    }

    /// The names of the parameters of classes' procedures, kept apart from the other names.
    /// `arena` is the one holding the object table.
    pub fn parameters(arena: ArenaId) -> Self {
        NameRecords { arena, kind: CopyKind::Type8, records: HashMap::new() }
    }

    /// The record holding `name`, given in the project's ANSI code page, appended on first use.
    /// A NUL ends the name. Names are shared only when their bytes are identical.
    pub fn intern(&mut self, arenas: &mut Arenas, name: &[u8]) -> Ref {
        let name = name.split(|&byte| byte == 0).next().unwrap_or_default();
        let (arena, kind) = (self.arena, self.kind);
        let record = *self.records.entry(name.to_vec()).or_insert_with(|| {
            let records = &mut arenas.0[arena.0].records;
            let mut data = name.to_vec();
            data.push(0);
            data.resize(data.len().next_multiple_of(4), 0);
            records.push(Record { name: None, body: Body::Copy { kind, data } });
            records.len() - 1
        });
        Ref { arena, record, offset: 0 }
    }
}
