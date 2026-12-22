//! Layout of a module's data: where each module-level variable and each `Static`
//! local lives, and how large the two blocks are.
//!
//! Every variable starts on a multiple of its alignment, which never exceeds
//! four bytes. A standard module's data ends with a four-byte reserved slot.

/// Alignment no variable or record member exceeds.
const MAX_ALIGNMENT: u16 = 4;
/// Largest offset a data block may reach.
const MAX_BLOCK_SIZE: u32 = 0xFFE8;
/// The reserved slot that closes a standard module's data.
const RESERVED_SLOT_SIZE: u16 = 4;

/// What a variable or record member holds, as far as storage is concerned.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum DataKind {
    Byte,
    Boolean,
    Integer,
    Long,
    Single,
    Double,
    Currency,
    Date,
    Decimal,
    /// A variable-length string.
    String,
    Variant,
    /// `Object` or a class reference, `As New` or not.
    Object,
    /// `String * n`: `n` UTF-16 units stored in place.
    FixedString(u16),
    /// An array without bounds: a pointer to its descriptor.
    DynamicArray,
    /// A fixed-size array variable: the block holds its descriptor, the
    /// elements are allocated separately.
    FixedArray { element: Box<DataKind>, dimensions: u16 },
    /// A fixed-size array inside a record: the elements are stored in place.
    InlineArray { element: Box<DataKind>, elements: u32 },
    /// A user-defined type, with its members in declaration order.
    Record(Vec<DataKind>),
}

/// Why a block could not be laid out.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LayoutError {
    /// A block, record or in-place array passes the 64 KB limit.
    TooLarge,
    /// A record or array element occupies no storage.
    Empty,
}

/// Storage a kind needs. `bias` is the number of bytes of the `size` that come
/// before the address the variable is known by.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Footprint {
    pub size: u32,
    pub alignment: u16,
    pub bias: u16,
}

impl DataKind {
    /// The storage a variable of this kind occupies.
    pub fn footprint(&self) -> Result<Footprint, LayoutError> {
        let plain = |size: u32, alignment: u16| Footprint { size, alignment, bias: 0 };
        Ok(match self {
            DataKind::Byte => plain(1, 1),
            DataKind::Boolean | DataKind::Integer => plain(2, 2),
            DataKind::Long
            | DataKind::Single
            | DataKind::String
            | DataKind::Object
            | DataKind::DynamicArray => plain(4, 4),
            DataKind::Double | DataKind::Currency | DataKind::Date => plain(8, MAX_ALIGNMENT),
            DataKind::Decimal | DataKind::Variant => plain(16, MAX_ALIGNMENT),
            DataKind::FixedString(units) => plain(2 * u32::from(*units), 1),
            DataKind::FixedArray { element, dimensions } => {
                if element.footprint()?.size == 0 {
                    return Err(LayoutError::Empty);
                }
                // Data kept ahead of the descriptor: an interface id for
                // object elements, the element type code otherwise.
                let bias: u16 = if **element == DataKind::Object { 16 } else { 4 };
                let extra_dimensions = u32::from(*dimensions).saturating_sub(1);
                Footprint {
                    size: 0x18 + 8 * extra_dimensions + u32::from(bias),
                    alignment: MAX_ALIGNMENT,
                    bias,
                }
            }
            DataKind::InlineArray { element, elements } => {
                let item = element.footprint()?;
                if item.size == 0 {
                    return Err(LayoutError::Empty);
                }
                let stride = item.size.next_multiple_of(u32::from(item.alignment));
                let size = stride
                    .checked_mul(*elements)
                    .filter(|&size| size <= MAX_BLOCK_SIZE)
                    .ok_or(LayoutError::TooLarge)?;
                plain(size, item.alignment)
            }
            DataKind::Record(members) => {
                let mut block = DataBlock::default();
                for member in members {
                    block.place(member)?;
                }
                let alignment = block.alignment.max(1);
                let size = u32::from(block.size).next_multiple_of(u32::from(alignment));
                if size == 0 {
                    return Err(LayoutError::Empty);
                }
                plain(size, alignment)
            }
        })
    }
}

/// A block being filled from offset 0 upward.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct DataBlock {
    size: u16,
    alignment: u16,
}

impl DataBlock {
    /// Append a variable and return the offset it is addressed by.
    pub fn place(&mut self, kind: &DataKind) -> Result<u16, LayoutError> {
        let footprint = kind.footprint()?;
        let start = self.reserve(footprint.size, footprint.alignment)?;
        Ok(start + footprint.bias)
    }

    /// Append a value of `size` bytes aligned to that size, or to four bytes
    /// if it is larger.
    pub(crate) fn place_sized(&mut self, size: u32) -> Result<u16, LayoutError> {
        self.reserve(size, size.clamp(1, u32::from(MAX_ALIGNMENT)) as u16)
    }

    /// The bytes used so far.
    pub fn size(&self) -> u16 {
        self.size
    }

    fn reserve(&mut self, size: u32, alignment: u16) -> Result<u16, LayoutError> {
        let start = u32::from(self.size).next_multiple_of(u32::from(alignment));
        let end = start.checked_add(size).filter(|&end| end <= MAX_BLOCK_SIZE);
        let end = end.ok_or(LayoutError::TooLarge)?;
        self.size = end as u16;
        self.alignment = self.alignment.max(alignment);
        Ok(start as u16)
    }
}

/// One module-level variable to lay out.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DataItem {
    pub kind: DataKind,
    /// Declared `Public` or `Global`.
    pub is_public: bool,
}

/// The data of a standard module.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DataLayout {
    /// `(index of the item, offset)` in the order the block is filled:
    /// `Public` variables first, then the rest, each in declaration order.
    pub placements: Vec<(usize, u16)>,
    /// Size of the block, reserved slot included.
    pub size: u16,
}

/// Lay out the module-level variables of a standard module.
pub fn layout_module_data(items: &[DataItem]) -> Result<DataLayout, LayoutError> {
    let mut block = DataBlock::default();
    let mut placements = Vec::with_capacity(items.len());
    for is_public in [true, false] {
        for (index, item) in items.iter().enumerate() {
            if item.is_public == is_public {
                placements.push((index, block.place(&item.kind)?));
            }
        }
    }
    // A module without variables still has two bytes of data.
    if block.size == 0 {
        block.size = 2;
    }
    block.reserve(u32::from(RESERVED_SLOT_SIZE), MAX_ALIGNMENT)?;
    Ok(DataLayout { placements, size: block.size })
}

#[cfg(test)]
#[path = "tests/module_data_tests.rs"]
mod tests;
