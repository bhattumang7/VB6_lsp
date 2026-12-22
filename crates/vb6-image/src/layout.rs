//! Where a pointer's target ends up in its arena's section.

use crate::arena::{Body, CopyKind, Declare};
use crate::stubs;
use crate::{Arenas, ImageError, Record, Ref};

/// How one record counts: `size` emitted bytes that pointers reach from `bias` bytes into its
/// `len` bytes of data.
struct Shape {
    len: u32,
    bias: u32,
    size: u32,
}

impl Shape {
    fn plain(len: usize) -> Self {
        let len = len as u32;
        Shape { len, bias: 0, size: len }
    }
}

fn shape(record: &Record, native: bool) -> Result<Shape, ImageError> {
    Ok(match &record.body {
        Body::ObjectTable(_) | Body::ObjectInfo(_) => unreachable!("counted by their own rules"),
        Body::ProjectInfo(_) => Shape::plain(crate::ProjectInfo::LEN),
        Body::PrivateObject(object) => Shape::plain(object.data.len()),
        Body::Accessors(accessors) => {
            Shape { len: accessors.len, bias: 8, size: accessors.emitted_len()? }
        }
        Body::Copy { data, .. }
        | Body::Type5 { data, .. }
        | Body::Type6 { data, .. }
        | Body::Type9 { data, .. }
        | Body::Type10 { data, .. }
        | Body::Type21 { data, .. } => Shape::plain(data.len()),
        Body::TypeTable(table) => Shape::plain(table.data.len()),
        Body::Parameters(parameters) => Shape {
            len: parameters.data.len() as u32,
            bias: 0,
            size: parameters.elements()?.1 as u32,
        },
        Body::Declare(Declare::Static { .. }) => Shape::plain(0),
        Body::Declare(Declare::Dynamic { data, .. }) => Shape::plain(data.len()),
        Body::ProcStub { len, .. } => {
            let size = if native { 0 } else { stubs::PROC.len() as u32 };
            Shape { len: *len, bias: 2, size }
        }
        Body::MethodStub { len, .. } => {
            // In native code the size is one byte plus the rest of the jump stub.
            let size = if native { 1 } else { stubs::METHOD.len() as u32 };
            Shape { len: *len, bias: 4, size }
        }
        // Type 14 is counted although nothing is written for it.
        Body::Unemitted { kind: 14, len } => Shape::plain(*len as usize),
        Body::Unemitted { .. } => Shape::plain(0),
    })
}

/// The offset of `at` in the section of its arena. A pointer that no record covers gives the
/// length of the whole arena.
pub(crate) fn offset_of(arenas: &Arenas, at: Ref, native: bool) -> Result<u32, ImageError> {
    arenas.record(at)?;
    let mut total = 0u32;
    for (index, record) in arenas.arena(at.arena)?.records.iter().enumerate() {
        let here = index == at.record;
        if let Body::ObjectTable(table) = &record.body {
            if here {
                if at.offset == 0 {
                    return Ok(total);
                }
                // A method name list is placed as if the table opened the section.
                if table.list_offsets().any(|list| list == at.offset) {
                    return Ok(at.offset);
                }
                if at.offset < table.entries_end() {
                    return Ok(total + at.offset);
                }
            }
            total += table.emitted_len();
            continue;
        }
        if let Body::ObjectInfo(info) = &record.body {
            if here && at.offset < info.addressed_len() {
                return Ok(total + at.offset);
            }
            total += info.counted_len()?;
            continue;
        }
        let Shape { len, bias, size } = shape(record, native)?;
        if size == 0 {
            continue;
        }
        // The native method stub is also addressed where its jump starts.
        let jump = match record.body {
            Body::MethodStub { .. } if native => stubs::METHOD_JUMP.len() as u32 - 1,
            _ => 0,
        };
        if here {
            let mut offset = at.offset;
            if offset == 0 {
                if !matches!(record.body, Body::Copy { kind: CopyKind::Type11 | CopyKind::Type12, .. }) {
                    return Ok(total);
                }
                offset = 4;
            }
            if matches!(record.body, Body::Unemitted { .. }) {
                return Err(ImageError::Record("pointer into the middle of a type 14 record"));
            }
            if offset >= bias && offset < bias + size && offset < len {
                return Ok(total + offset - bias);
            }
            if offset >= 11 && offset < 11 + jump {
                return Ok(total + 8 + offset - 11);
            }
        }
        total += size + jump;
    }
    Ok(total)
}
