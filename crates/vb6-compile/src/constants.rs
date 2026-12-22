//! The constant table of one module, which the operands of its procedures index.

use vb6_image::{Constant, Ref};

/// What one constant table entry points at.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ConstantEntry {
    /// A record.
    Record(Ref),
    /// A place in uninitialised storage.
    Storage(u32),
}

impl From<Ref> for ConstantEntry {
    fn from(record: Ref) -> Self {
        ConstantEntry::Record(record)
    }
}

/// The largest entry count whose capacity still fits the table's 16-bit fields.
const LIMIT: usize = 0x8000;
const FIRST_CAPACITY: u16 = 0x20;

/// One module's constant table: one entry per distinct thing pointed at, numbered in order of first use
/// across all of the module's procedures.
#[derive(Debug, Default)]
pub struct ConstantTable {
    records: Vec<ConstantEntry>,
    capacity: u16,
}

impl ConstantTable {
    pub fn new() -> Self {
        Self::default()
    }

    /// The operand that names `entry`, adding it to the table on first use.
    pub fn intern(&mut self, entry: impl Into<ConstantEntry>) -> u16 {
        let entry = entry.into();
        // Room is made before the lookup, so a repeated use of a full table grows it too.
        if self.records.len() == usize::from(self.capacity) {
            if self.records.len() == LIMIT {
                unimplemented!("a constant table of more than 0x8000 entries");
            }
            self.capacity = match self.capacity {
                0 => FIRST_CAPACITY,
                full => full * 2,
            };
        }
        let index = self.records.iter().position(|&known| known == entry).unwrap_or_else(|| {
            self.records.push(entry);
            self.records.len() - 1
        });
        index as u16
    }

    /// The entry count, stored at offset 0x28 of the object information.
    pub fn count(&self) -> u16 {
        self.records.len() as u16
    }

    /// The entry capacity, stored at offset 0x2A of the object information.
    pub fn capacity(&self) -> u16 {
        self.capacity
    }

    /// The entries in operand order.
    pub fn entries(&self) -> Vec<Constant> {
        self.records
            .iter()
            .map(|&entry| match entry {
                ConstantEntry::Record(record) => Constant::Record(record),
                ConstantEntry::Storage(offset) => Constant::Storage(offset),
            })
            .collect()
    }
}
