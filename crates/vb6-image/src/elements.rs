//! The variable-length type elements of parameter lists and member descriptions.

use std::collections::BTreeMap;

use vb6_object::SectionId;

use crate::encode::at;
use crate::{Arenas, Emitter, ImageError, ImageSink, Ref};

pub(crate) struct Element {
    /// Offset of the element in the record.
    pub(crate) offset: u32,
    /// Offset of the pointer the element holds, for the element types that have one.
    pub(crate) pointer: Option<u32>,
}

const PAST_END: ImageError = ImageError::Record("type element runs past its record");

fn word(data: &[u8], at: usize) -> Result<usize, ImageError> {
    data.get(at..at + 2).map(|b| usize::from(u16::from_le_bytes([b[0], b[1]]))).ok_or(PAST_END)
}

/// The element at `at`: its length and pointer position.
fn element(data: &[u8], at: usize) -> Result<(usize, Option<u32>), ImageError> {
    let first = *data.get(at).ok_or(PAST_END)?;
    let extended = first & 0x40 != 0;
    let kind = first & 0x1F;
    let mut len = 1;
    if extended {
        let count = word(data, (at + 2) & !1)?;
        len = ((at + 2) & !1) - at + 2;
        if count != 0 {
            len = ((at + len + 3) & !3) - at + 8 * count;
        }
    }
    if matches!(kind, 0x11 | 0x13 | 0x14 | 0x1C | 0x1D) {
        len = ((at + len + 3) & !3) - at + 4;
    }
    let pointer = if !matches!(kind, 0x13 | 0x14 | 0x1C | 0x1D) {
        None
    } else if extended {
        Some(((at + 6) & !3) + 8 * word(data, (at + 2) & !1)?)
    } else {
        Some((at + 4) & !3)
    };
    Ok((len, pointer.map(|p| p as u32)))
}

/// The `count` elements from `start`, and where the last one ends.
pub(crate) fn walk(data: &[u8], start: usize, count: usize) -> Result<(Vec<Element>, usize), ImageError> {
    let mut offset = start;
    let mut elements = Vec::new();
    for _ in 0..count {
        let (len, pointer) = element(data, offset)?;
        elements.push(Element { offset: offset as u32, pointer });
        offset += len;
    }
    if offset > data.len() {
        return Err(PAST_END);
    }
    Ok((elements, offset))
}

impl Emitter {
    /// Links the elements' pointers for a record emitted at `off`. Each fixup goes to the word
    /// boundary after its element, counted in the section.
    #[allow(clippy::too_many_arguments)]
    pub(crate) fn link_elements(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        section: SectionId,
        off: u32,
        elements: &[Element],
        links: &BTreeMap<u32, Ref>,
    ) -> Result<(), ImageError> {
        for element in elements {
            if let Some(pointer) = element.pointer {
                let from = (off + element.offset + 4) & !3;
                self.link(sink, arenas, at(section, from), links.get(&pointer).copied())?;
            }
        }
        Ok(())
    }
}
