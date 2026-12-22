use vb6_object::SectionId;

use crate::{
    Accessors, ImageError, ObjectInfo, ObjectTable, PrivateObject, ProjectInfo, TypeTable,
};

/// An arena inside [`Arenas`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct ArenaId(pub usize);

/// A pointer to a place in a record. `offset` counts from the start of the record's data; in an
/// [`ObjectTable`] it counts from the start of the emitted table.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Ref {
    pub arena: ArenaId,
    pub record: usize,
    pub offset: u32,
}

/// A 32-bit word that is either a plain value or a pointer.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Word {
    Value(u32),
    Ref(Ref),
}

/// The records that make up one section.
#[derive(Debug)]
pub struct TypeArena {
    pub section: SectionId,
    pub records: Vec<Record>,
}

/// Every arena that pointers may lead into.
#[derive(Debug, Default)]
pub struct Arenas(pub Vec<TypeArena>);

impl Arenas {
    pub fn push(&mut self, arena: TypeArena) -> ArenaId {
        self.0.push(arena);
        ArenaId(self.0.len() - 1)
    }

    pub(crate) fn arena(&self, id: ArenaId) -> Result<&TypeArena, ImageError> {
        self.0.get(id.0).ok_or(ImageError::Record("pointer into a missing arena"))
    }

    pub(crate) fn record(&self, at: Ref) -> Result<&Record, ImageError> {
        self.arena(at.arena)?
            .records
            .get(at.record)
            .ok_or(ImageError::Record("pointer to a missing record"))
    }
}

#[derive(Debug)]
pub struct Record {
    /// The symbol registered for this record; without one it gets a generated symbol.
    pub name: Option<Vec<u8>>,
    pub body: Body,
}

/// Records whose data is taken over unchanged.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CopyKind {
    Type1,
    Type2,
    Type3,
    Type4,
    Type8,
    Type15,
    /// Pointers to these lead to their second word, which is also what their symbol names.
    Type11,
    Type12,
}

/// Where the code of a procedure lives: its descriptor follows `code_len` bytes of code.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ProcCode {
    pub section: SectionId,
    pub code_len: u16,
}

/// A `Declare` statement's record.
#[derive(Debug)]
pub enum Declare {
    /// Bound by the linker: nothing is emitted, two import symbols are defined.
    Static {
        /// `None` when the function comes from the runtime library.
        dll: Option<Vec<u8>>,
        /// The function name, or `#n` for an ordinal.
        function: Vec<u8>,
    },
    /// Bound on first call through the stub at offset 0x18.
    Dynamic {
        /// The whole record; its flags word at 0x0A has bit 0 clear.
        data: Vec<u8>,
        library: Option<Ref>,
        function: Option<Ref>,
    },
}

/// A parameter description list: a count at 0, pointers at 4, 0x14 and 0x18, a pointer array of
/// `count` entries, and `count` variable-length elements from offset 0x1E.
#[derive(Debug)]
pub struct Parameters {
    pub data: Vec<u8>,
    pub link_04: Option<Ref>,
    pub array: Vec<Option<Ref>>,
    pub link_14: Option<Ref>,
    pub link_18: Option<Ref>,
    /// Pointers inside elements, keyed by their offset in `data`.
    pub element_links: std::collections::BTreeMap<u32, Ref>,
}

#[derive(Debug)]
pub enum Body {
    ObjectTable(ObjectTable),
    ProjectInfo(ProjectInfo),
    ObjectInfo(Box<ObjectInfo>),
    PrivateObject(Box<PrivateObject>),
    Copy { kind: CopyKind, data: Vec<u8> },
    /// Pointers at 4, 8 and 0x0C.
    Type5 { data: Vec<u8>, links: [Option<Ref>; 3] },
    /// A pointer at 0 and a cache word at 4 that lives in uninitialised storage.
    Type6 { data: Vec<u8>, link: Option<Ref> },
    Declare(Declare),
    /// Pointers at 0 and 4, a storage pointer at 8.
    Type9 { data: Vec<u8>, links: [Option<Ref>; 2] },
    /// Pointers at 0, 0x10 and 0x14, a storage pointer at 0x18.
    Type10 { data: Vec<u8>, links: [Option<Ref>; 3] },
    TypeTable(TypeTable),
    Parameters(Parameters),
    /// The entry stub of a p-code procedure. `len` is the record's data length.
    ProcStub { len: u32, proc: ProcCode },
    /// The entry stub of a class method: `slot` is stored in the stub.
    MethodStub { len: u32, proc: ProcCode, slot: u16 },
    /// The accessor stubs of a public variable.
    Accessors(Accessors),
    /// Pointers at 0 and 4, a storage pointer at 0x10.
    Type21 {
        data: Vec<u8>,
        links: [Option<Ref>; 2],
        /// In native code the storage symbol carries this name instead of the record's.
        native_name: Option<Vec<u8>>,
    },
    /// Record types that put nothing in the section.
    Unemitted { kind: u8, len: u32 },
}
