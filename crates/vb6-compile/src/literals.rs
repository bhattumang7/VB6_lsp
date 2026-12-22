//! The string literals of a project, each stored once as a length-prefixed Unicode string.

use std::collections::HashMap;

use vb6_image::{ArenaId, Arenas, Body, CopyKind, Record, Ref};

/// The literal records of a project, all in one arena.
#[derive(Debug)]
pub struct StringLiterals {
    arena: ArenaId,
    records: HashMap<String, usize>,
}

impl StringLiterals {
    pub fn new(arena: ArenaId) -> Self {
        StringLiterals { arena, records: HashMap::new() }
    }

    /// The record holding `value`, appended to the arena on first use. Literals are shared only
    /// when they are identical, including case.
    pub fn intern(&mut self, arenas: &mut Arenas, value: &str) -> Ref {
        let arena = self.arena;
        let record = *self.records.entry(value.to_owned()).or_insert_with(|| {
            let records = &mut arenas.0[arena.0].records;
            records.push(record(value));
            records.len() - 1
        });
        Ref { arena, record, offset: 0 }
    }
}

/// Byte length, UTF-16 code units and a terminating zero unit, filled to a multiple of four.
fn record(value: &str) -> Record {
    let units: Vec<u8> = value.encode_utf16().flat_map(u16::to_le_bytes).collect();
    let length = u32::try_from(units.len()).expect("a string literal is shorter than 4 GiB");
    let mut data = length.to_le_bytes().to_vec();
    data.extend(units);
    data.extend([0; 2]);
    data.resize(data.len().next_multiple_of(4), 0);
    Record { name: None, body: Body::Copy { kind: CopyKind::Type11, data } }
}
