//! A p-code procedure as the program holds it: the code, then the descriptor the engine is
//! entered with, then the descriptor's tables.

mod release;
mod slot;

use std::collections::BTreeMap;
use std::fmt;

use vb6_image::{ProcDescriptor, Ref};

pub(crate) use release::ReleaseTable;
pub use slot::{ArrayType, RecordType, Slot, SlotKind};

const DESCRIPTOR_LEN: usize = 0x18;
/// The frame offset below which the locals start.
const FRAME_TOP: i32 = -0x81;

/// The end of the parameter area of a procedure without parameters.
pub const NO_PARAMETERS_END: i16 = 0x0C;
/// The lowest frame offset of a procedure without locals.
pub const EMPTY_FRAME_LOW: i16 = -0x84;

/// A numeric line label.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct LineNumber {
    /// Where the labelled code starts.
    pub code_offset: u16,
    pub line: u16,
}

/// What a finished procedure is made of.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Procedure {
    pub code: Vec<u8>,
    /// Frame offset just past the parameters.
    pub parameters_end: i16,
    /// The lowest frame offset in use.
    pub frame_low: i16,
    /// The descriptor's flag word: 2 under `Option Compare Text`, 4 under
    /// `Option Compare Database`, 0x10 for a `Friend` procedure, 0x20 for a procedure that
    /// handles an event or implements an interface member.
    pub flags: u16,
    /// A function's result variable.
    pub result: Option<Slot>,
    /// Temporaries released by offset alone.
    pub temporaries_by_offset: Vec<i16>,
    /// Typed temporaries that live as long as the frame.
    pub temporaries: Vec<Slot>,
    /// The local variables, in name-table order; parameters are not among them.
    pub locals: Vec<Slot>,
    /// The same two kinds of temporaries for the second table.
    pub statement_temporaries_by_offset: Vec<i16>,
    pub statement_temporaries: Vec<Slot>,
    /// Numeric labels, in the order their nodes are held: last first mentioned, first.
    pub line_numbers: Vec<LineNumber>,
    /// The values that one-byte operands too small for them refer to by index.
    pub wide_operands: Vec<u16>,
}

impl Default for Procedure {
    fn default() -> Self {
        Procedure {
            code: Vec::new(),
            parameters_end: NO_PARAMETERS_END,
            frame_low: EMPTY_FRAME_LOW,
            flags: 0,
            result: None,
            temporaries_by_offset: Vec::new(),
            temporaries: Vec::new(),
            locals: Vec::new(),
            statement_temporaries_by_offset: Vec::new(),
            statement_temporaries: Vec::new(),
            line_numbers: Vec::new(),
            wide_operands: Vec::new(),
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ProcedureError {
    /// The procedure does not fit the 16-bit offsets of its descriptor.
    TooLarge,
    /// An array's bounds header does not have the length its dimension count calls for.
    BoundsHeader,
    /// An array's bounds header needs a target that was not given.
    MissingHeaderTarget,
}

impl fmt::Display for ProcedureError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(match self {
            ProcedureError::TooLarge => "procedure too large",
            ProcedureError::BoundsHeader => "array bounds header of the wrong length",
            ProcedureError::MissingHeaderTarget => "array bounds header without its target",
        })
    }
}

impl std::error::Error for ProcedureError {}

impl Procedure {
    /// Lays out the code and its descriptor. `object_info` is the record of the module's object
    /// information.
    pub fn assemble(&self, object_info: Ref) -> Result<ProcDescriptor, ProcedureError> {
        let mut data = self.code.clone();
        data.resize(data.len().next_multiple_of(4), 0);
        let descriptor = data.len();
        let mut links = BTreeMap::from([(u32_offset(descriptor)?, object_info)]);
        data.resize(descriptor + DESCRIPTOR_LEN, 0);

        let mut frame = ReleaseTable::new();
        if let Some(result) = &self.result {
            frame.push_result(result)?;
        }
        for &offset in &self.temporaries_by_offset {
            frame.push_offset(offset);
        }
        for slot in self.temporaries.iter().chain(&self.locals) {
            frame.push(slot)?;
        }
        append(&mut data, &mut links, frame)?;

        let mut statement = ReleaseTable::new();
        for &offset in &self.statement_temporaries_by_offset {
            statement.push_offset(offset);
        }
        for slot in &self.statement_temporaries {
            statement.push(slot)?;
        }
        data.resize(data.len().next_multiple_of(4), 0);
        let second = data.len();
        append(&mut data, &mut links, statement)?;

        let mut lines = self.line_numbers.clone();
        vb6_object::sort_by(&mut lines, |a, b| a.code_offset.cmp(&b.code_offset));
        let line_table = data.len();
        if !lines.is_empty() {
            push_word(&mut data, count(lines.len())?);
            for line in &lines {
                push_word(&mut data, line.code_offset);
                push_word(&mut data, line.line);
            }
        }
        let wide_table = data.len();
        if !self.wide_operands.is_empty() {
            push_word(&mut data, count(self.wide_operands.len())?);
            for &value in &self.wide_operands {
                push_word(&mut data, value);
            }
        }
        if data.len() > usize::from(u16::MAX) {
            return Err(ProcedureError::TooLarge);
        }

        // Everything is below 64K, so the offsets fit.
        let relative = |at: usize| (at - descriptor) as u16;
        let mut put = |field: usize, value: u16| {
            data[descriptor + field..descriptor + field + 2].copy_from_slice(&value.to_le_bytes());
        };
        put(0x04, (i32::from(self.parameters_end) - 5) as u16 & !3);
        put(0x06, (FRAME_TOP - i32::from(self.frame_low)) as u16 & !3);
        put(0x08, descriptor as u16);
        put(0x0A, relative(second));
        put(0x0C, self.flags);
        if !lines.is_empty() {
            put(0x0E, relative(line_table));
        }
        if !self.wide_operands.is_empty() {
            put(0x10, relative(wide_table));
        }
        Ok(ProcDescriptor { data, descriptor, links })
    }
}

fn append(
    data: &mut Vec<u8>,
    links: &mut BTreeMap<u32, Ref>,
    table: ReleaseTable,
) -> Result<(), ProcedureError> {
    let base = data.len();
    let (bytes, pointers) = table.finish()?;
    data.extend(bytes);
    for (at, to) in pointers {
        links.insert(u32_offset(base + at)?, to);
    }
    Ok(())
}

fn u32_offset(at: usize) -> Result<u32, ProcedureError> {
    u32::try_from(at).map_err(|_| ProcedureError::TooLarge)
}

fn count(len: usize) -> Result<u16, ProcedureError> {
    u16::try_from(len).map_err(|_| ProcedureError::TooLarge)
}

fn push_word(data: &mut Vec<u8>, value: u16) {
    data.extend(value.to_le_bytes());
}
