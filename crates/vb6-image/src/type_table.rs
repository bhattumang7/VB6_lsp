//! Descriptor tables of variable-length entries, and procedure descriptors with their tables.

use std::collections::BTreeMap;

use vb6_object::SectionId;

use crate::encode::at;
use crate::{Arenas, Emitter, ImageError, ImageSink, Ref};

/// A table: its byte length, a count at 6 and entries from 0x0C. `links` are the pointers it
/// holds, keyed by their offset in `data`.
#[derive(Debug, Default)]
pub struct TypeTable {
    pub data: Vec<u8>,
    pub links: BTreeMap<u32, Ref>,
}

/// A procedure's code followed by its descriptor and the descriptor's tables.
#[derive(Debug)]
pub struct ProcDescriptor {
    pub data: Vec<u8>,
    /// Offset of the descriptor in `data`; the code ends there.
    pub descriptor: usize,
    /// Pointers, keyed by their offset in `data`.
    pub links: BTreeMap<u32, Ref>,
}

const PAST_END: ImageError = ImageError::Record("descriptor table runs past its data");

fn byte(data: &[u8], at: usize) -> Result<u8, ImageError> {
    data.get(at).copied().ok_or(PAST_END)
}

fn word(data: &[u8], at: usize) -> Result<u16, ImageError> {
    Ok(u16::from_le_bytes([byte(data, at)?, byte(data, at + 1)?]))
}

/// The length of the list behind a record entry's header.
fn list_len(data: &[u8], header: usize) -> Result<usize, ImageError> {
    Ok((usize::from(word(data, header)?) * 8).saturating_sub(8))
}

fn header(data: &[u8], entry: usize) -> Result<usize, ImageError> {
    Ok(entry + if byte(data, entry + 8)? & 0x60 != 0 { 0x20 } else { 0x10 })
}

/// The length of the entry at `entry`.
fn entry_len(data: &[u8], entry: usize) -> Result<usize, ImageError> {
    let flags = word(data, entry + 2)?;
    let floor = if flags & 0x400 != 0 { 6 } else { 0 };
    Ok(match flags & 0xF {
        1..=3 | 11 => floor.max(if flags & 0x2000 != 0 { 8 } else { 4 }),
        4 | 10 => 10,
        6 => floor.max(4),
        8 => 6,
        9 => 0x1C,
        5 => {
            let kind = word(data, entry + 8)?;
            if flags & 0x100 != 0 {
                if kind & 0x60 != 0 {
                    0x20
                } else if kind & 0xF == 10 {
                    0x0E
                } else {
                    0x0A
                }
            } else {
                let plain = !matches!(kind & 0xF, 1..=3) && kind & 0x60 == 0;
                if plain && flags & 0x80 != 0 && flags & 0x2200 == 0 {
                    0
                } else {
                    let header = header(data, entry)?;
                    let extra = if byte(data, header + 2)? & 0xE0 != 0 { 4 } else { 0 };
                    let base = if kind & 0x60 != 0 { 0x38 } else { 0x28 };
                    list_len(data, header)? + extra + base
                }
            }
        }
        _ => 0,
    })
}

/// The pointer fields of the entry at `entry`, as offsets in `data`.
fn pointer_fields(data: &[u8], entry: usize) -> Result<Vec<usize>, ImageError> {
    let flags = word(data, entry + 2)?;
    let mut fields = Vec::new();
    if flags & 0xF == 9 && flags & 0x60 != 0 {
        fields.push(entry + 8);
    }
    if flags & 0xF == 5 {
        // Only entries without flag 0x100 have a header.
        let wide = byte(data, entry + 8)? & 0x60 != 0;
        if wide {
            fields.push(entry + 0x0C);
        }
        if flags & 0x100 == 0 {
            let header = header(data, entry)?;
            let kind = byte(data, header + 2)?;
            if kind & 0x20 != 0 {
                fields.push(entry + if wide { 0x38 } else { 0x28 } + list_len(data, header)?);
            } else if kind & 0x40 != 0 {
                fields.push(entry + 0x28 + list_len(data, header)?);
            }
        }
    }
    Ok(fields)
}

/// Links the pointers of the table at `table` in the section content `out`, clearing their
/// fields. `links` is keyed by offsets `base` higher than positions relative to the table.
#[allow(clippy::too_many_arguments)]
pub(crate) fn link(
    emitter: &Emitter,
    sink: &mut dyn ImageSink,
    arenas: &Arenas,
    section: SectionId,
    out: &mut [u8],
    table: usize,
    links: &BTreeMap<u32, Ref>,
    base: u32,
) -> Result<(), ImageError> {
    let mut entry = table + 0x0C;
    for _ in 0..word(out, table + 6)? {
        for field in pointer_fields(out, entry)? {
            let to = links.get(&(base + (field - table) as u32)).copied();
            out.get_mut(field..field + 4).ok_or(PAST_END)?.fill(0);
            emitter.link(sink, arenas, at(section, field as u32), to)?;
        }
        entry += entry_len(out, entry)?;
    }
    Ok(())
}

impl ProcDescriptor {
    /// The part of `data` that goes into the procedure's section.
    fn extent(&self) -> Result<(usize, usize), ImageError> {
        let data = &self.data;
        let here = self.descriptor;
        // The descriptor names its trailing tables by signed offsets from itself.
        let table = |field: usize| -> Result<Option<usize>, ImageError> {
            let offset = word(data, here + field)? as i16;
            match offset {
                0 => Ok(None),
                _ => here.checked_add_signed(offset.into()).map(Some).ok_or(PAST_END),
            }
        };
        let end = if let Some(t) = table(0x10)? {
            t + 2 * usize::from(word(data, t)?) + 2
        } else if let Some(t) = table(0x0E)? {
            t + 4 * usize::from(word(data, t)?) + 2
        } else if let Some(t) = table(0x0A)? {
            t + usize::from(word(data, t)?)
        } else {
            here + 0x18 + usize::from(word(data, here + 0x18)?)
        };
        let start = here.checked_sub(usize::from(word(data, here + 8)?)).ok_or(PAST_END)?;
        if start > end || end > data.len() {
            return Err(PAST_END);
        }
        Ok((start, end))
    }

    /// Produces the content of the procedure's section.
    pub(crate) fn emit(
        &self,
        emitter: &Emitter,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        section: SectionId,
    ) -> Result<Vec<u8>, ImageError> {
        let (start, end) = self.extent()?;
        let mut out = self.data[start..end].to_vec();
        let here = self.descriptor - start;
        let to = self.links.get(&(self.descriptor as u32)).copied();
        emitter.link(sink, arenas, at(section, here as u32), to)?;
        link(emitter, sink, arenas, section, &mut out, here + 0x18, &self.links, (self.descriptor + 0x18) as u32)?;
        let second = word(&out, here + 0x0A)? as i16;
        if second != 0 {
            let table = here.checked_add_signed(second.into()).ok_or(PAST_END)?;
            link(emitter, sink, arenas, section, &mut out, table, &self.links, (table + start) as u32)?;
        }
        Ok(out)
    }
}
