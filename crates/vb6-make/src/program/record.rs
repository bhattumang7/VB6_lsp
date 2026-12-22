//! Encoded pieces of the program: bytes and the places in them that refer elsewhere.

use vb6_object::{Anchor, ObjectBuilder, ObjectError, SectionId};

/// What four bytes of a record refer to.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Reference {
    /// The address of a place in a section or in the uninitialised storage.
    Address(Anchor),
    /// The address of a symbol.
    Symbol(Vec<u8>),
    /// A call into the runtime library's export with this ordinal; relative to
    /// the next instruction.
    RuntimeCall(u16),
}

/// A reference held at `offset`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Fixup {
    pub offset: u32,
    pub to: Reference,
}

/// The content of a section, or of the start of one, with its references in
/// the order they are recorded.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Record {
    pub bytes: Vec<u8>,
    pub fixups: Vec<Fixup>,
}

const ABSOLUTE: u32 = 0;
const RELATIVE: u32 = 1;

impl Record {
    pub(crate) fn apply(&self, object: &mut ObjectBuilder, section: SectionId) -> Result<(), ObjectError> {
        for fixup in &self.fixups {
            let at = Anchor { section, offset: fixup.offset };
            match &fixup.to {
                Reference::Address(target) => object.add_fixup(at, *target, ABSOLUTE)?,
                Reference::Symbol(name) => object.add_symbol_fixup(at, name, ABSOLUTE)?,
                Reference::RuntimeCall(ordinal) => {
                    object.add_import_fixup(at, None, format!("#{ordinal}").as_bytes(), RELATIVE)?;
                }
            }
        }
        Ok(())
    }
}

/// Bytes being laid out front to back.
#[derive(Debug, Default)]
pub(crate) struct Buffer(pub Vec<u8>);

impl Buffer {
    pub fn offset(&self) -> u32 {
        self.0.len() as u32
    }

    pub fn put(&mut self, bytes: &[u8]) {
        self.0.extend_from_slice(bytes);
    }

    pub fn word(&mut self, value: u16) {
        self.put(&value.to_le_bytes());
    }

    pub fn dword(&mut self, value: u32) {
        self.put(&value.to_le_bytes());
    }

    /// The text up to its first NUL, with a terminating NUL.
    pub fn string(&mut self, text: &[u8]) {
        self.put(until_nul(text));
        self.0.push(0);
    }

    /// Zeros up to the next multiple of eight.
    pub fn align(&mut self) {
        self.0.resize(self.0.len().next_multiple_of(8), 0);
    }
}

pub(crate) fn until_nul(text: &[u8]) -> &[u8] {
    text.split(|&b| b == 0).next().unwrap_or(text)
}
