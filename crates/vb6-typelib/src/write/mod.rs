//! The type library an ActiveX project publishes: stored as the program's `TYPELIB` resource
//! number 1, whose bytes are also the `.TLB` file written for server support.
//!
//! [`build_library`] turns a description of the project ([`Project`]) into the ordered list of
//! operations that create the library ([`LibraryCall`]).

mod build;
mod calls;
mod members;
mod project;

pub use build::{build_library, BuildError};
pub use calls::*;
pub use project::*;
