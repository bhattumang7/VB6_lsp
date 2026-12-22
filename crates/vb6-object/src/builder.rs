use std::path::Path;

use crate::ObjectError;

/// A section added to an [`ObjectBuilder`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct SectionId(pub(crate) usize);

/// Attributes of a section; the low 16 bits can be changed after the section was added.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct SectionFlags(pub u32);

/// A place inside a section.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Anchor {
    pub section: SectionId,
    pub offset: u32,
}

/// Collects sections, fixups, symbols, imports and resources, then writes the object file.
#[derive(Debug, Default)]
pub struct ObjectBuilder {}

impl ObjectBuilder {
    /// `runtime_dll` is the library an import refers to when it names none.
    pub fn new(runtime_dll: &str) -> Self {
        unimplemented!("object builder for runtime {runtime_dll}")
    }

    /// Adds an empty section.
    pub fn add_section(&mut self, flags: SectionFlags) -> SectionId {
        unimplemented!("add section {flags:?}")
    }

    /// Replaces the low 16 bits of the section's flags.
    pub fn set_section_flags(&mut self, section: SectionId, flags: u16) {
        unimplemented!("set flags {flags:#x} on {section:?}")
    }

    /// Sets the content of a section, padded to four bytes except for resources.
    pub fn set_data(&mut self, section: SectionId, data: &[u8]) -> Result<(), ObjectError> {
        unimplemented!("set {} bytes on {section:?}", data.len())
    }

    /// Takes the content of a section from a file when the object is written.
    pub fn set_file(&mut self, section: SectionId, path: &Path, delete_after: bool) -> Result<(), ObjectError> {
        unimplemented!("content of {section:?} from {path:?}, delete {delete_after}")
    }

    /// Makes the four bytes at `at` refer to `target`.
    pub fn add_fixup(&mut self, at: Anchor, target: Anchor, flags: u32) -> Result<(), ObjectError> {
        unimplemented!("fixup {at:?} -> {target:?} flags {flags:#x}")
    }

    /// Makes the four bytes at `at` refer to the import slot of `name` in `dll`.
    pub fn add_import_fixup(&mut self, at: Anchor, dll: Option<&str>, name: &str, flags: u32) -> Result<(), ObjectError> {
        unimplemented!("import {dll:?}!{name} at {at:?} flags {flags:#x}")
    }

    /// Makes the four bytes at `at` refer to the symbol `name`, defined here or elsewhere.
    pub fn add_symbol_fixup(&mut self, at: Anchor, name: &str, flags: u32) -> Result<(), ObjectError> {
        unimplemented!("symbol {name} at {at:?} flags {flags:#x}")
    }

    /// Names a place, or declares an undefined symbol when `at` is `None`.
    pub fn define_symbol(&mut self, name: &str, at: Option<Anchor>) -> Result<(), ObjectError> {
        unimplemented!("symbol {name} at {at:?}")
    }

    /// Defines a symbol with a generated unique name and returns the name.
    pub fn define_unique_symbol(&mut self, at: Option<Anchor>) -> Result<String, ObjectError> {
        unimplemented!("unique symbol at {at:?}")
    }

    /// Names the thunk and the import slot of an imported function.
    pub fn define_import_symbol(&mut self, symbol: &str, dll: Option<&str>, name: &str) -> Result<(), ObjectError> {
        unimplemented!("import symbol {symbol} for {dll:?}!{name}")
    }

    /// Defines a symbol and exports it from the linked program.
    pub fn export(&mut self, name: &str, at: Anchor) -> Result<(), ObjectError> {
        unimplemented!("export {name} at {at:?}")
    }

    /// Sets where the program starts.
    pub fn set_entry(&mut self, at: Anchor) {
        unimplemented!("entry at {at:?}")
    }

    /// Reserves uninitialised storage, rounded up to four bytes.
    pub fn reserve_uninitialized(&mut self, size: u32) {
        unimplemented!("reserve {size} bytes")
    }

    /// Writes the object file. `file_name` is the name recorded in it, `timestamp` its time stamp.
    pub fn write(self, file_name: &str, timestamp: u32) -> Result<Vec<u8>, ObjectError> {
        unimplemented!("write {file_name} at {timestamp}")
    }
}
