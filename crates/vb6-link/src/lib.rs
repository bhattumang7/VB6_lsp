//! Linker: object files and libraries to a 32-bit Windows program.
//!
//! [`link`] takes the objects and libraries in command line order and returns the bytes of an
//! EXE or DLL. The image of an EXE has no base relocations; the image of a DLL has them.

mod archive;
mod bind;
mod coff;
mod error;
mod export_file;
mod exports;
mod image;
mod resolve;
mod sections;

pub use bind::{bind, BindError, Bound, Unchanged};
pub use error::{LinkError, Unresolved};
pub use export_file::export_file;

/// An object file or a library, in the order given to the linker.
#[derive(Debug, Clone)]
pub struct Input {
    /// The path it was given as; used in messages and to order import tables.
    pub name: String,
    pub data: Vec<u8>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Subsystem {
    Windows,
    Console,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub struct Version {
    pub major: u16,
    pub minor: u16,
}

/// What the linker is asked to do.
#[derive(Debug, Clone)]
pub struct LinkOptions {
    /// Name of the start symbol, without the leading underscore of its decoration.
    pub entry: String,
    /// File name of the output, without directories; a program that exports records it.
    pub output_name: String,
    pub base_address: u32,
    pub subsystem: Subsystem,
    pub subsystem_version: Version,
    /// The image version.
    pub version: Version,
    pub dll: bool,
    /// Write CodeView debug information.
    pub debug_info: bool,
    /// Drop unreferenced COMDAT sections.
    pub remove_unreferenced: bool,
    /// Sections merged into others, as `(from, to)`.
    pub merges: Vec<(String, String)>,
    /// Time stamp recorded in the image.
    pub timestamp: u32,
}

/// Links the inputs into the bytes of an image.
pub fn link(options: &LinkOptions, inputs: &[Input]) -> Result<Vec<u8>, LinkError> {
    if options.debug_info {
        unimplemented!("write CodeView debug information and the debug directory");
    }
    let mut program = resolve::Program::load(options, inputs)?;
    exports::add(&mut program, options)?;
    program.add_import_pointers();
    program.check_resolved(options)?;
    program.discard_unreferenced(options);
    let sections = sections::arrange(&program, options);
    image::write(&program, options, sections)
}

/// The import library that goes with a program that exports symbols.
pub fn import_library(_options: &LinkOptions, _inputs: &[Input]) -> Result<Vec<u8>, LinkError> {
    unimplemented!("write the import library of a program that exports symbols")
}
