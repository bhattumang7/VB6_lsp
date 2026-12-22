//! Where the variables of a class are within one of its instances.

use vb6_codegen::module_data::{DataBlock, DataItem, LayoutError};

/// The bytes of an instance ahead of the first variable.
const HEADER: u32 = 0x34;
/// The two four-byte slots that close an instance.
const CLOSING_SLOTS: u32 = 8;
/// The multiple the closing slots start on, which no variable's alignment exceeds.
const ALIGNMENT: u8 = 4;
/// The most bytes an instance may take.
const MOST_INSTANCE_SIZE: u32 = 0xFFE8;

/// One instance of a class.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct InstanceLayout {
    /// `(index of the item, offset in the instance)` in the order the variables are placed:
    /// `Public` variables first, then the rest, each in declaration order.
    pub placements: Vec<(usize, u16)>,
    pub size: u16,
    pub alignment: u8,
}

/// Lays out an instance of a class with the variables `items`, in declaration order.
///
/// The class must declare no events and implement no interfaces.
pub fn instance_layout(items: &[DataItem]) -> Result<InstanceLayout, LayoutError> {
    let mut block = DataBlock::default();
    let mut placements = Vec::with_capacity(items.len());
    for is_public in [true, false] {
        for (index, item) in items.iter().enumerate() {
            if item.is_public == is_public {
                // The header is a multiple of every alignment, so places within the block
                // keep theirs in the instance.
                placements.push((index, u32::from(block.place(&item.kind)?)));
            }
        }
    }
    let end = HEADER + u32::from(block.size());
    let size = end.next_multiple_of(ALIGNMENT.into()) + CLOSING_SLOTS;
    if size > MOST_INSTANCE_SIZE {
        return Err(LayoutError::TooLarge);
    }
    // Every place is inside the instance, whose size fits.
    let placements =
        placements.into_iter().map(|(index, at)| (index, (HEADER + at) as u16)).collect();
    Ok(InstanceLayout { placements, size: size as u16, alignment: ALIGNMENT })
}
