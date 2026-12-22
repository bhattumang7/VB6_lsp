//! The variables of a procedure's frame, as far as releasing them is concerned.

use vb6_image::Ref;

/// A variable or temporary in the frame.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Slot {
    /// Offset from the frame pointer.
    pub offset: i16,
    /// The symbol's member number; `None` when it has none.
    pub number: Option<u16>,
    /// The symbol's attributes keep the number out of the entry's numbered form.
    pub number_hidden: bool,
    pub kind: SlotKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum SlotKind {
    /// Holds nothing that has to be released.
    Plain,
    /// A number of `size` bytes held by a record, listed in a layout that has converted members.
    Number { size: u8 },
    /// A value of an `Enum` type held by a record: listed like a number, but its entry names no
    /// size.
    Enumeration,
    /// A variable-length string.
    Text,
    Variant,
    Object,
    /// A fixed-length string of `length` characters that is released, or converted as a record
    /// member.
    FixedText { length: u16 },
    Record(RecordType),
    Array(Box<ArrayType>),
}

/// A user-defined type, as its layout describes it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RecordType {
    /// The record's layout description, if it releases or converts anything.
    pub layout: Option<Ref>,
    /// The bytes a value takes in memory.
    pub size: u16,
    /// The layout marks members that are released through it.
    pub owns_members: bool,
    /// The layout marks numbered members.
    pub numbered_members: bool,
    /// The type reference carries its high attribute bit.
    pub marked: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ArrayType {
    /// Elements that need no release then leave the array without an entry (attribute bit 4).
    pub in_frame: bool,
    /// The entry carries no bounds header (attribute bit 3).
    pub no_header: bool,
    /// The elements are not examined (attribute bit 5).
    pub opaque: bool,
    pub element: SlotKind,
    /// The type code of the element.
    pub element_code: u8,
    /// The array's bounds header: a dimension count, a flag byte at 2, 0x18 bytes plus 8 for
    /// every dimension after the first. Unused with `no_header`.
    pub header: Vec<u8>,
    /// What the header points at: an interface identifier or a record description.
    pub header_target: Option<Ref>,
}
