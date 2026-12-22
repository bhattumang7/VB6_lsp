//! The object information record of a standard module.

use vb6_image::{Body, ObjectInfo, ProcCode, Record, Ref};

use crate::ConstantTable;

const LEN: usize = 0x38;

/// What the object information of a standard module is made of.
#[derive(Debug)]
pub struct StandardModule<'a> {
    /// The module's position in the object table.
    pub index: u16,
    /// The object table.
    pub object_table: Ref,
    /// The module's descriptor in the object table.
    pub descriptor: Ref,
    /// Where the module's 8 bytes of uninitialised storage for this record start.
    pub data_base: u32,
    /// One entry per slot; `Declare` statements take a slot and have no code.
    pub slots: Vec<Option<ProcCode>>,
    /// How many procedure descriptors have bit 3 of their flag word set.
    pub flagged_procedures: u16,
    pub constants: &'a ConstantTable,
}

impl StandardModule<'_> {
    pub fn object_info(&self) -> Record {
        let slots = u16::try_from(self.slots.len()).expect("a module has fewer than 0x10000 slots");
        let mut data = vec![0; LEN];
        for (at, value) in [
            (0x00, 1),
            (0x02, self.index),
            (0x20, slots),
            (0x22, self.flagged_procedures),
            (0x28, self.constants.count()),
            (0x2A, self.constants.capacity()),
        ] {
            data[at..at + 2].copy_from_slice(&value.to_le_bytes());
        }
        Record {
            name: None,
            body: Body::ObjectInfo(Box::new(ObjectInfo {
                data,
                table: Some(self.object_table),
                private_object: None,
                object: self.descriptor,
                data_base: self.data_base,
                methods: Some(self.slots.clone()),
                constants: self.constants.entries(),
                optional: None,
            })),
        }
    }
}
