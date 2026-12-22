//! The description of a module's data: its size and the variables that have to be released.

use std::collections::HashMap;

use vb6_image::{ArenaId, Arenas, Body, CopyKind, Record, Ref, TypeTable};

use crate::procedure::{ProcedureError, ReleaseTable, Slot};

/// A description's bytes and the pointers in them.
type Key = (Vec<u8>, Vec<(usize, Ref)>);

/// The description records of a project. Modules with equal descriptions share one.
#[derive(Debug)]
pub struct ModuleDataRecords {
    arena: ArenaId,
    records: HashMap<Key, usize>,
    guids: HashMap<[u8; 16], usize>,
}

impl ModuleDataRecords {
    /// `arena` is the one holding the object table.
    pub fn new(arena: ArenaId) -> Self {
        ModuleDataRecords { arena, records: HashMap::new(), guids: HashMap::new() }
    }

    /// The record for a module with `size` bytes of data. `variables` are the module's variables
    /// in the order the module lists its members, their offsets counted from the start of the data.
    pub fn intern(
        &mut self,
        arenas: &mut Arenas,
        size: u16,
        variables: &[Slot],
    ) -> Result<Ref, ProcedureError> {
        let mut table = ReleaseTable::new();
        for variable in variables {
            table.push(variable)?;
        }
        let (mut data, links) = table.finish()?;
        data[2..4].copy_from_slice(&size.to_le_bytes());
        Ok(self.share(arenas, data, links))
    }

    /// The record holding an identifier, which everything naming it shares.
    pub(crate) fn guid(&mut self, arenas: &mut Arenas, guid: [u8; 16]) -> Ref {
        let arena = self.arena;
        let record = *self.guids.entry(guid).or_insert_with(|| {
            let records = &mut arenas.0[arena.0].records;
            let body = Body::Copy { kind: CopyKind::Type3, data: guid.to_vec() };
            records.push(Record { name: None, body });
            records.len() - 1
        });
        Ref { arena, record, offset: 0 }
    }

    /// The record holding a finished table, which equal tables share.
    pub(crate) fn share(
        &mut self,
        arenas: &mut Arenas,
        data: Vec<u8>,
        links: Vec<(usize, Ref)>,
    ) -> Ref {
        let arena = self.arena;
        let record = *self.records.entry((data, links)).or_insert_with_key(|(data, links)| {
            let mut data = data.clone();
            data.resize(data.len().next_multiple_of(4), 0);
            // A table is below 64K, so its offsets fit.
            let links = links.iter().map(|&(at, to)| (at as u32, to)).collect();
            let records = &mut arenas.0[arena.0].records;
            records.push(Record { name: None, body: Body::TypeTable(TypeTable { data, links }) });
            records.len() - 1
        });
        Ref { arena, record, offset: 0 }
    }
}
