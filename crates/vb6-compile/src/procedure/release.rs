//! The table of frame entries that have to be released when a procedure is left.

use vb6_image::Ref;

use super::{ArrayType, ProcedureError, Slot, SlotKind};

const HEADER_LEN: usize = 0x0C;
/// The bounds header of a one-dimensional array.
const BOUNDS_LEN: usize = 0x18;

const TEXT: u16 = 1;
const VARIANT: u16 = 2;
const OBJECT: u16 = 3;
const FIXED_TEXT: u16 = 4;
const ARRAY: u16 = 5;
const PLAIN: u16 = 6;
const RECORD: u16 = 9;
const KIND: u16 = 0x0F;
const BY_LAYOUT: u16 = 0x20;
const NUMBERED_MEMBERS: u16 = 0x40;
const IN_FRAME: u16 = 0x80;
const NO_HEADER: u16 = 0x100;
const OPAQUE: u16 = 0x200;
const HAS_NUMBER: u16 = 0x400;
const MARKED: u16 = 0x1000;
const WIDE_NUMBER: u16 = 0x2000;

/// A finished table and its pointers, keyed by their offset in it.
type Table = (Vec<u8>, Vec<(usize, Ref)>);

/// A table being filled: a 12-byte header (length, count of entries to initialise at 4, entry
/// count at 6, flags at 0x0B) followed by the entries.
pub(crate) struct ReleaseTable {
    data: Vec<u8>,
    links: Vec<(usize, Ref)>,
    initialised: u16,
    count: u16,
    has_result: bool,
    /// Set by the first record with numbered members; later entries carry their number too.
    numbered: bool,
}

/// What a type needs: the entry's flag word and the pointer to the record layout, if any.
struct Traits {
    flags: u16,
    layout: Option<Ref>,
}

impl ReleaseTable {
    pub(crate) fn new() -> Self {
        ReleaseTable {
            data: vec![0; HEADER_LEN],
            links: Vec::new(),
            initialised: 0,
            count: 0,
            has_result: false,
            numbered: false,
        }
    }

    /// An entry that only names a frame offset.
    pub(super) fn push_offset(&mut self, offset: i16) {
        let at = self.grow(4);
        self.put(at, offset as u16);
        self.put(at + 2, PLAIN);
        self.count += 1;
    }

    /// The entry for the function result.
    pub(super) fn push_result(&mut self, slot: &Slot) -> Result<(), ProcedureError> {
        self.push_slot(slot, true)
    }

    /// The entry for `slot`, if its type needs one.
    pub(crate) fn push(&mut self, slot: &Slot) -> Result<(), ProcedureError> {
        self.push_slot(slot, false)
    }

    pub(crate) fn finish(mut self) -> Result<Table, ProcedureError> {
        let length = u16::try_from(self.data.len()).map_err(|_| ProcedureError::TooLarge)?;
        self.put(0, length);
        self.put(4, self.initialised);
        self.put(6, self.count);
        self.data[0x0B] = self.has_result.into();
        Ok((self.data, self.links))
    }

    fn grow(&mut self, len: usize) -> usize {
        let at = self.data.len();
        self.data.resize(at + len, 0);
        at
    }

    fn put(&mut self, at: usize, value: u16) {
        self.data[at..at + 2].copy_from_slice(&value.to_le_bytes());
    }

    /// The flags of a type on its own, without what the symbol adds. 0 means no release.
    fn traits(&mut self, kind: &SlotKind, of_symbol: bool) -> Traits {
        let mut layout = None;
        let flags = match kind {
            SlotKind::Plain => 0,
            SlotKind::Text => TEXT,
            SlotKind::Variant => VARIANT,
            SlotKind::Object => OBJECT,
            // Only a variable of its own is released, never an array element.
            SlotKind::FixedText { .. } if of_symbol => FIXED_TEXT,
            SlotKind::FixedText { .. } => 0,
            SlotKind::Record(record) => {
                let mut flags = RECORD;
                if record.owns_members {
                    flags |= BY_LAYOUT;
                }
                if record.numbered_members {
                    self.numbered = true;
                    flags |= NUMBERED_MEMBERS;
                    if record.marked {
                        flags |= MARKED;
                    }
                }
                if flags & (BY_LAYOUT | NUMBERED_MEMBERS) != 0 {
                    layout = Some(record.layout);
                } else if !self.numbered {
                    flags = 0;
                }
                flags
            }
            SlotKind::Array(array) => {
                ARRAY
                    | if array.no_header { NO_HEADER } else { 0 }
                    | if array.opaque { OPAQUE } else { 0 }
                    | if array.in_frame { IN_FRAME } else { 0 }
            }
        };
        Traits { flags, layout }
    }

    fn push_slot(&mut self, slot: &Slot, result: bool) -> Result<(), ProcedureError> {
        // The element is examined first: it can turn the numbered form on for the array itself.
        let element = match &slot.kind {
            SlotKind::Array(array) if array.no_header || !array.opaque => {
                let mut element = self.traits(&array.element, false);
                if element.flags != 0 && self.numbered {
                    element.flags |= WIDE_NUMBER;
                }
                element
            }
            _ => Traits { flags: 0, layout: None },
        };
        let Traits { mut flags, layout } = self.traits(&slot.kind, true);
        if flags == 0 {
            return Ok(());
        }
        let tag = match slot.number {
            Some(number) if !slot.number_hidden => number.wrapping_add(1) & 0x0FFF,
            _ => 0,
        };
        if tag != 0 {
            flags |= HAS_NUMBER;
        }
        if self.numbered {
            flags |= WIDE_NUMBER;
        }
        let Some(length) = entry_len(flags, element.flags, &slot.kind)? else {
            return Ok(());
        };
        let at = self.grow(length);
        self.put(at, slot.offset as u16);
        self.put(at + 2, flags);
        if tag != 0 {
            self.put(at + 4, tag);
        }
        let mut initialise = false;
        match &slot.kind {
            SlotKind::FixedText { length } => {
                self.put(at + 8, *length);
                initialise = true;
            }
            SlotKind::Record(_) => {
                if let Some(layout) = layout {
                    self.links.push((at + 8, layout));
                }
            }
            SlotKind::Array(array) => {
                self.put(at + 8, element.flags);
                if !array.no_header {
                    self.put_bounds(at, array, element.flags)?;
                    initialise = array.opaque || !array.in_frame;
                }
                if let Some(layout) = element.layout {
                    self.links.push((at + 0x0C, layout));
                }
            }
            _ => {}
        }
        if flags & WIDE_NUMBER != 0 {
            self.put(at + 6, slot.number.unwrap_or(u16::MAX));
        }
        self.count += 1;
        self.initialised += u16::from(initialise);
        self.has_result |= result;
        Ok(())
    }

    /// Copies the bounds header into the array entry at `at` and fills what follows it.
    fn put_bounds(&mut self, at: usize, array: &ArrayType, element: u16) -> Result<(), ProcedureError> {
        let list = list_len(&array.header)?;
        let wide = element & (BY_LAYOUT | NUMBERED_MEMBERS) != 0;
        let header = at + if wide { 0x20 } else { 0x10 };
        self.data[header..header + array.header.len()].copy_from_slice(&array.header);
        let kind = array.header[2];
        let narrow_tail = at + 0x28 + list;
        let tail = match kind {
            _ if kind & 0x40 != 0 => Some(narrow_tail),
            _ if kind & 0x20 != 0 => Some(at + if wide { 0x38 } else { 0x28 } + list),
            _ => None,
        };
        if let Some(tail) = tail {
            let target = array.header_target.ok_or(ProcedureError::MissingHeaderTarget)?;
            self.links.push((tail, target));
        } else if kind & 0x80 != 0 {
            self.put(narrow_tail, u16::from(array.element_code & 0x3F));
        }
        Ok(())
    }
}

/// The length of the per-dimension part of a bounds header, which must be complete.
fn list_len(header: &[u8]) -> Result<usize, ProcedureError> {
    let dimensions = match header {
        [low, high, ..] => usize::from(u16::from_le_bytes([*low, *high])),
        _ => return Err(ProcedureError::BoundsHeader),
    };
    let list = (dimensions * 8).saturating_sub(8);
    if header.len() != BOUNDS_LEN + list {
        return Err(ProcedureError::BoundsHeader);
    }
    Ok(list)
}

/// The length of an entry, or `None` if the type gets no entry after all.
fn entry_len(flags: u16, element: u16, kind: &SlotKind) -> Result<Option<usize>, ProcedureError> {
    let floor = if flags & HAS_NUMBER != 0 { 6 } else { 0 };
    let length = match flags & KIND {
        TEXT | VARIANT | OBJECT => floor.max(if flags & WIDE_NUMBER != 0 { 8 } else { 4 }),
        FIXED_TEXT => 10,
        RECORD => 0x1C,
        _ => {
            let SlotKind::Array(array) = kind else { return Ok(None) };
            let wide = element & (BY_LAYOUT | NUMBERED_MEMBERS) != 0;
            if array.no_header {
                if element & (BY_LAYOUT | NUMBERED_MEMBERS) != 0 {
                    0x20
                } else {
                    0x0A
                }
            } else {
                let releases = matches!(element & KIND, TEXT | VARIANT | OBJECT)
                    || element & (BY_LAYOUT | NUMBERED_MEMBERS) != 0;
                if !releases && flags & IN_FRAME != 0 && flags & (WIDE_NUMBER | OPAQUE) == 0 {
                    return Ok(None);
                }
                let list = list_len(&array.header)?;
                let extra = if array.header[2] & 0xE0 != 0 { 4 } else { 0 };
                list + extra + if wide { 0x38 } else { 0x28 }
            }
        }
    };
    Ok(Some(length))
}
