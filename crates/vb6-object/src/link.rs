//! Places the object refers to, fixups and symbols.

/// What a relocation can point into. The order is that of the unnamed symbols in the object.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum Target {
    Uninitialized,
    Thunks,
    LookupTable,
    AddressTable,
    ImportNames,
    ResourceData,
    /// A section of code or data, by index.
    Section(usize),
}

/// A place; each distinct one gets one unnamed symbol.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) struct Place {
    pub(crate) target: Target,
    pub(crate) offset: i32,
}

impl Place {
    pub(crate) fn new(target: Target, offset: u32) -> Self {
        Self { target, offset: offset as i32 }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Referent {
    Place(Place),
    /// The thunk of the import with this number.
    Import(u32),
    /// A symbol, by its index in the symbol table.
    Symbol(usize),
}

#[derive(Debug, Clone, Copy)]
pub(crate) struct Fixup {
    pub(crate) offset: u32,
    pub(crate) relative: bool,
    pub(crate) to: Referent,
}

#[derive(Debug, Default)]
pub(crate) struct Symbol {
    /// `None` while the symbol is undefined.
    pub(crate) place: Option<Place>,
    /// Set for `__imp_` names: the number of the import whose address slot the symbol names.
    pub(crate) import: Option<u32>,
}
