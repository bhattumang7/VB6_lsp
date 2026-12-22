//! Program image records of a VB6 project.
//!
//! The compiler keeps each table it places in the program as a list of records in a
//! [`TypeArena`]. An [`Emitter`] turns an arena into the bytes of one section and reports the
//! fixups, symbols and further sections to an [`ImageSink`]; [`Emitter::finish_project`] writes
//! the project tables and the root record.

mod accessors;
mod arena;
mod elements;
mod encode;
mod error;
mod layout;
mod object_info;
mod object_table;
mod private_object;
mod project;
mod project_info;
mod sink;
mod stubs;
mod type_table;

pub use accessors::Accessors;
pub use arena::{
    ArenaId, Arenas, Body, CopyKind, Declare, Parameters, ProcCode, Record, Ref, TypeArena, Word,
};
pub use encode::Emitter;
pub use error::ImageError;
pub use object_info::{Constant, Control, ObjectInfo, OptionalInfo};
pub use object_table::{BssSymbol, ObjectDescriptor, ObjectStorage, ObjectTable};
pub use private_object::{Method, PrivateObject, Variable};
pub use project::{ModuleOutput, ProjectHeader, ProjectSections, PROJECT_HEADER_LEN};
pub use project_info::ProjectInfo;
pub use sink::ImageSink;
pub use type_table::{ProcDescriptor, TypeTable};
