use std::collections::BTreeSet;
use std::io::Cursor;
use std::path::Path;

use crate::imports::{Imports, THUNK_SIZE};
use crate::link::{Fixup, Place, Referent, Symbol, Target};
use crate::names::NameTable;
use crate::resources::Resources;
use crate::section::{Section, RESOURCE};
use crate::{ansi, writer, ObjectError};

/// The longest resource, import function or export name, in ANSI bytes.
const LONGEST_NAME: usize = 254;
const LONGEST_LIBRARY_NAME: usize = 264;

/// A section added to an [`ObjectBuilder`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct SectionId(pub(crate) usize);

impl SectionId {
    /// The uninitialised storage: an [`Anchor`] here names a place in what
    /// [`ObjectBuilder::reserve_uninitialized`] reserved. It can only be referred to.
    pub const UNINITIALIZED: SectionId = SectionId(usize::MAX);
}

/// Attributes of a section; the low 16 bits can be changed after the section was added.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct SectionFlags(pub u32);

/// A place inside a section.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Anchor {
    pub section: SectionId,
    pub offset: u32,
}

impl Anchor {
    fn place(self) -> Place {
        let target = match self.section {
            SectionId::UNINITIALIZED => Target::Uninitialized,
            SectionId(index) => Target::Section(index),
        };
        Place::new(target, self.offset)
    }
}

/// The identifier of a resource type, name or language.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ResourceId<'a> {
    Number(u16),
    /// A name, compared and stored in upper case. One starting with `#` is read as a number.
    Name(&'a str),
}

impl ResourceId<'_> {
    fn bytes(self) -> Result<Vec<u8>, ObjectError> {
        match self {
            Self::Number(number) => Ok(format!("#{number}").into_bytes()),
            Self::Name(name) => {
                let mut bytes = limited(name, LONGEST_NAME)?;
                bytes.make_ascii_uppercase();
                Ok(bytes)
            }
        }
    }
}

fn limited(name: &str, limit: usize) -> Result<Vec<u8>, ObjectError> {
    let bytes = ansi::encode(name);
    if bytes.len() > limit {
        return Err(ObjectError::NameTooLong(name.to_string()));
    }
    Ok(bytes)
}

/// Collects sections, fixups, symbols, imports and resources, then writes the object file.
///
/// Bit 0 of a fixup's flags makes it relative to the instruction that follows; the other bits
/// have no effect.
#[derive(Debug, Default)]
pub struct ObjectBuilder {
    runtime_dll: String,
    pub(crate) sections: Vec<Section>,
    pub(crate) resource_sections: BTreeSet<usize>,
    pub(crate) resources: Resources,
    pub(crate) resource_version: (u16, u16),
    pub(crate) symbols: NameTable<Symbol>,
    unique_symbols: u32,
    pub(crate) places: BTreeSet<Place>,
    pub(crate) imports: Imports,
    /// The relocation count of the code section.
    pub(crate) text_relocations: u32,
    pub(crate) uninitialized: u32,
    pub(crate) directives: Vec<u8>,
    pub(crate) entry: Option<Anchor>,
}

impl ObjectBuilder {
    /// `runtime_dll` is the library an import refers to when it names none.
    pub fn new(runtime_dll: &str) -> Self {
        Self { runtime_dll: runtime_dll.to_string(), ..Self::default() }
    }

    fn section(&mut self, section: SectionId) -> &mut Section {
        &mut self.sections[section.0]
    }

    /// Adds an empty section of code or data.
    pub fn add_section(&mut self, flags: SectionFlags) -> SectionId {
        if flags.0 & RESOURCE != 0 {
            unimplemented!("a resource section needs a type and a name: use add_resource");
        }
        self.sections.push(Section::new(flags.0));
        SectionId(self.sections.len() - 1)
    }

    /// Adds the section holding one resource.
    pub fn add_resource(
        &mut self,
        flags: SectionFlags,
        kind: ResourceId<'_>,
        name: ResourceId<'_>,
        language: ResourceId<'_>,
    ) -> Result<SectionId, ObjectError> {
        let name = name.bytes()?;
        let kind = kind.bytes()?;
        let language = language.bytes()?;
        let index = self.sections.len();
        if !self.resources.insert(&kind, &name, &language, index) {
            return Err(ObjectError::DuplicateResource);
        }
        self.sections.push(Section::new(flags.0 | RESOURCE));
        self.resource_sections.insert(index);
        Ok(SectionId(index))
    }

    /// Sets the version recorded in the resource directories.
    pub fn set_resource_version(&mut self, major: u16, minor: u16) {
        self.resource_version = (major, minor);
    }

    /// Replaces the low 16 bits of the section's flags.
    pub fn set_section_flags(&mut self, section: SectionId, flags: u16) {
        let section = self.section(section);
        section.flags = section.flags & !0xFFFF | u32::from(flags);
    }

    /// Sets the content of a section, padded to four bytes except for resources.
    pub fn set_data(&mut self, section: SectionId, data: &[u8]) -> Result<(), ObjectError> {
        self.section(section).set_data(data);
        Ok(())
    }

    /// Gives a section empty content that can be written piece by piece.
    pub fn open_stream(&mut self, section: SectionId) -> &mut Cursor<Vec<u8>> {
        self.section(section).open_stream()
    }

    /// Takes the content of a section from a file when the object is written.
    pub fn set_file(&mut self, section: SectionId, path: &Path, delete_after: bool) -> Result<(), ObjectError> {
        self.section(section).set_file(path.to_path_buf(), delete_after)
    }

    fn fixup(&mut self, at: Anchor, to: Referent, flags: u32) {
        let relative = flags & 1 != 0;
        // A relative reference to a thunk is resolved here and needs no relocation.
        if !(relative && matches!(to, Referent::Import(_))) {
            self.text_relocations += 1;
        }
        self.section(at.section).fixups.push(Fixup { offset: at.offset, relative, to });
    }

    /// Makes the four bytes at `at` refer to `target`.
    pub fn add_fixup(&mut self, at: Anchor, target: Anchor, flags: u32) -> Result<(), ObjectError> {
        let place = target.place();
        self.places.insert(place);
        self.fixup(at, Referent::Place(place), flags);
        Ok(())
    }

    /// The number of the import; its first use adds the thunk and the thunk's relocation.
    fn import(&mut self, dll: Option<&str>, name: &str) -> Result<u32, ObjectError> {
        let mut library = match dll {
            Some(dll) => limited(dll, LONGEST_LIBRARY_NAME)?,
            None => ansi::encode(&self.runtime_dll),
        };
        if !library.contains(&b'.') {
            library.extend_from_slice(b".DLL");
        }
        let name = limited(name, LONGEST_NAME)?;
        let (number, new) = self.imports.intern(&library, &name);
        if new {
            self.places.insert(Place::new(Target::Thunks, number * THUNK_SIZE));
            self.text_relocations += 1;
        }
        Ok(number)
    }

    /// Makes the four bytes at `at` refer to the thunk of `name` in `dll`. A name of the form
    /// `#n` imports by ordinal.
    pub fn add_import_fixup(&mut self, at: Anchor, dll: Option<&str>, name: &str, flags: u32) -> Result<(), ObjectError> {
        let number = self.import(dll, name)?;
        self.fixup(at, Referent::Import(number), flags);
        Ok(())
    }

    /// Makes the four bytes at `at` refer to the symbol `name`, defined here or elsewhere.
    pub fn add_symbol_fixup(&mut self, at: Anchor, name: &str, flags: u32) -> Result<(), ObjectError> {
        let index = self.symbols.intern(&ansi::encode(name));
        self.fixup(at, Referent::Symbol(index), flags);
        Ok(())
    }

    fn define(&mut self, name: &[u8], place: Option<Place>) -> Result<(), ObjectError> {
        let index = self.symbols.intern(name);
        let Some(place) = place else { return Ok(()) };
        let symbol = self.symbols.value_mut(index);
        if symbol.place.is_some_and(|old| old != place) {
            let name = self.symbols.name(index).iter().map(|&b| ansi::decode(b)).collect();
            return Err(ObjectError::DuplicateSymbol(name));
        }
        symbol.place = Some(place);
        Ok(())
    }

    /// Names a place, or declares an undefined symbol when `at` is `None`.
    pub fn define_symbol(&mut self, name: &str, at: Option<Anchor>) -> Result<(), ObjectError> {
        self.define(&ansi::encode(name), at.map(Anchor::place))
    }

    /// Defines a symbol with a generated unique name and returns the name.
    pub fn define_unique_symbol(&mut self, at: Option<Anchor>) -> Result<String, ObjectError> {
        self.unique_symbols += 1;
        let name = format!("___vba@@{:08}", self.unique_symbols);
        self.define_symbol(&name, at)?;
        Ok(name)
    }

    /// Names the thunk (`symbol`) and the address slot (`__imp_symbol`) of an imported function.
    pub fn define_import_symbol(&mut self, symbol: &str, dll: Option<&str>, name: &str) -> Result<(), ObjectError> {
        let number = self.import(dll, name)?;
        let symbol = ansi::encode(symbol);
        self.define(&symbol, Some(Place::new(Target::Thunks, number * THUNK_SIZE)))?;
        let mut slot = b"__imp_".to_vec();
        slot.extend_from_slice(&symbol);
        let index = self.symbols.intern(&slot);
        self.symbols.value_mut(index).import = Some(number);
        Ok(())
    }

    /// Defines a symbol and exports it from the linked program.
    pub fn export(&mut self, name: &str, at: Anchor) -> Result<(), ObjectError> {
        let name = limited(name, LONGEST_NAME)?;
        self.define(&name, Some(at.place()))?;
        self.directives.extend_from_slice(b" -export:");
        self.directives.extend_from_slice(&name);
        Ok(())
    }

    /// Sets where the program starts.
    pub fn set_entry(&mut self, at: Anchor) {
        self.entry = Some(at);
    }

    /// Reserves uninitialised storage, rounded up to four bytes, and returns its offset.
    pub fn reserve_uninitialized(&mut self, size: u32) -> u32 {
        let offset = self.uninitialized;
        self.uninitialized = offset.wrapping_add(crate::section::pad4(size));
        offset
    }

    /// The content of the type library resource (type `TYPELIB`, name 1), if there is one.
    pub fn type_library(&self) -> Result<Option<Vec<u8>>, ObjectError> {
        match self.resources.find(b"TYPELIB", b"#1") {
            Some(index) => self.sections[index].load(SectionId(index)).map(Some),
            None => Ok(None),
        }
    }

    /// Writes the object file. `file_name` is the name recorded in it, `timestamp` its time stamp.
    pub fn write(self, file_name: &str, timestamp: u32) -> Result<Vec<u8>, ObjectError> {
        writer::write(&self, file_name, timestamp)
    }
}
