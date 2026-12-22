//! Compiles the bound modules of a project into the tables of its program image.

mod constants;
mod literals;

pub use constants::ConstantTable;
pub use literals::StringLiterals;
