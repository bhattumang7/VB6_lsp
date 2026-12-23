//! The constant table of a module and the instruction operands that index it.
//!
//! There is one table per module, shared by every kind of operand and every
//! procedure. An entry is numbered when the first instruction that names it is
//! emitted, so the numbers follow the order of the operands in the code, not
//! the order in which the source mentions the things.

use std::ops::{Index, IndexMut, Range};

use vb6_syntax::frontend::token::TypeSuffix;

/// The largest entry count the table's 16-bit fields can hold.
const LIMIT: usize = 0x8000;

/// What one entry of the constant table refers to.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Constant {
    /// A string literal, by value.
    Str(String),
    /// A procedure of this module that is called, by its index.
    Procedure(usize),
    /// A procedure of another standard module that is called, by the module's
    /// index in the project and the procedure's index in that module.
    ModuleProcedure { module: usize, proc_idx: usize },
    /// A `Declare`d DLL procedure that is called, by its index among the
    /// procedures of the module declaring it; `module` is `None` for the module
    /// being lowered. Declarations of the same import are one entry of the
    /// constant table, which the consumer of the constants has to merge.
    Declare { module: Option<usize>, proc_idx: usize },
    /// A variable of another standard module, by the module's index in the
    /// project and the variable's index in that module.
    ModuleVariable { module: usize, var_idx: usize },
    /// A runtime library function that is called, by the name's symbol and the
    /// type suffix it is written with (`Chr$` and `Chr` are different
    /// functions).
    Runtime { name: u32, suffix: TypeSuffix },
    /// The create descriptor of a class (`New`, an `As New` variable), by the
    /// class name's symbol.
    ClassDescriptor(u32),
    /// The interface of the class being lowered, which a call of one of its
    /// own procedures names.
    OwnInterface,
    /// A class's interface, by the class name's symbol.
    Interface(u32),
    /// The interface of `As Object` (IDispatch).
    ObjectInterface,
    /// The item list of a `Print #`, `Write #` or `Input #` statement: a count
    /// and one code byte per item.
    ItemList(Vec<u8>),
    /// A type descriptor, by the value the expression tree carries for it.
    Descriptor(u32),
}

/// A two-byte operand of a procedure's code that indexes the constant table.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ConstantUse {
    /// Offset of the operand's first byte from the start of the code.
    pub offset: u32,
    /// The entry it names.
    pub index: u16,
}

/// The constant table of one module while its procedures are numbered.
#[derive(Debug, Default)]
pub(crate) struct ConstantTable {
    entries: Vec<Constant>,
}

impl ConstantTable {
    fn intern(&mut self, constant: Constant) -> u16 {
        let index = match self.entries.iter().position(|known| *known == constant) {
            Some(index) => index,
            None => {
                self.entries.push(constant);
                self.entries.len() - 1
            }
        };
        index as u16
    }

    /// Whether there are more entries than the table can hold. The numbers
    /// written are then not to be used.
    pub(crate) fn overflowed(&self) -> bool {
        self.entries.len() > LIMIT
    }

    /// Number the operands of one finished procedure, in code order, and write
    /// the numbers into it.
    pub(crate) fn number(&mut self, mut code: Code) -> (Vec<u8>, Vec<ConstantUse>) {
        code.refs.sort_by_key(|(offset, _)| *offset);
        let uses = code
            .refs
            .into_iter()
            .map(|(offset, constant)| {
                let index = self.intern(constant);
                code.bytes[offset..offset + 2].copy_from_slice(&index.to_le_bytes());
                ConstantUse { offset: offset as u32, index }
            })
            .collect();
        (code.bytes, uses)
    }

    pub(crate) fn into_entries(self) -> Vec<Constant> {
        self.entries
    }
}

/// Instruction bytes whose constant operands are not numbered yet. Pieces can
/// be assembled in any order; the operands move with their bytes.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub(crate) struct Code {
    bytes: Vec<u8>,
    refs: Vec<(usize, Constant)>,
}

impl Code {
    pub(crate) fn new() -> Self {
        Self::default()
    }

    pub(crate) fn len(&self) -> usize {
        self.bytes.len()
    }

    pub(crate) fn push(&mut self, byte: u8) {
        self.bytes.push(byte);
    }

    pub(crate) fn extend_from_slice(&mut self, bytes: &[u8]) {
        self.bytes.extend_from_slice(bytes);
    }

    /// Append `other`, keeping its operands attached to their bytes.
    pub(crate) fn extend(&mut self, other: Code) {
        self.append(&other);
    }

    /// Append `other`, keeping its operands attached to their bytes.
    pub(crate) fn append(&mut self, other: &Code) {
        let base = self.bytes.len();
        self.bytes.extend_from_slice(&other.bytes);
        self.refs.extend(other.refs.iter().map(|(offset, c)| (base + offset, c.clone())));
    }

    /// Append the operand that names `constant`.
    pub(crate) fn push_constant(&mut self, constant: Constant) {
        self.refs.push((self.bytes.len(), constant));
        self.bytes.extend_from_slice(&[0, 0]);
    }

    /// The piece of this code in `range`, with the operands that start in it.
    pub(crate) fn slice(&self, range: Range<usize>) -> Code {
        Code {
            bytes: self.bytes[range.clone()].to_vec(),
            refs: self
                .refs
                .iter()
                .filter(|(offset, _)| range.contains(offset))
                .map(|(offset, c)| (offset - range.start, c.clone()))
                .collect(),
        }
    }
}

impl Index<usize> for Code {
    type Output = u8;
    fn index(&self, index: usize) -> &u8 {
        &self.bytes[index]
    }
}

impl IndexMut<usize> for Code {
    fn index_mut(&mut self, index: usize) -> &mut u8 {
        &mut self.bytes[index]
    }
}

impl Index<Range<usize>> for Code {
    type Output = [u8];
    fn index(&self, range: Range<usize>) -> &[u8] {
        &self.bytes[range]
    }
}

impl IndexMut<Range<usize>> for Code {
    fn index_mut(&mut self, range: Range<usize>) -> &mut [u8] {
        &mut self.bytes[range]
    }
}

#[cfg(test)]
#[path = "tests/constants_tests.rs"]
mod tests;
