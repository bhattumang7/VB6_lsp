//! Object file writer: sections, fixups, symbols, imports and resources.
//!
//! An [`ObjectBuilder`] collects what the compiler produces for one program and writes a single
//! 32-bit COFF object file for the linker. Sections are laid out in the order they were added.

mod builder;
mod error;

pub use builder::{Anchor, ObjectBuilder, SectionFlags, SectionId};
pub use error::ObjectError;
