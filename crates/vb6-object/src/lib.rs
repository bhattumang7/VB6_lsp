//! Object file writer: sections, fixups, symbols, imports and resources.
//!
//! An [`ObjectBuilder`] collects what the compiler produces for one program and writes a single
//! 32-bit COFF object file for the linker. The file always has the same thirteen sections. Code
//! and data sections are all gathered into `.text`, ordered by the class in bits 4-7 of their
//! flags (higher first) and then by size.

mod builder;
mod code_page;
mod coff;
mod error;
mod image;
mod imports;
mod link;
mod names;
mod resources;
mod section;
mod sort;
mod writer;

pub use builder::{Anchor, ObjectBuilder, ResourceId, SectionFlags, SectionId};
pub use error::ObjectError;
pub use sort::sort_by;
