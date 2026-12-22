//! Compiles the bound modules of a project into the tables of its program image.

mod constants;
mod literals;
mod procedure;

pub use constants::ConstantTable;
pub use literals::StringLiterals;
pub use procedure::{
    ArrayType, LineNumber, Procedure, ProcedureError, RecordType, Slot, SlotKind, EMPTY_FRAME_LOW,
    NO_PARAMETERS_END,
};
