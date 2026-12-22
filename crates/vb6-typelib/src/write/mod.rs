//! The type library an ActiveX project publishes: stored as the program's `TYPELIB` resource
//! number 1, whose bytes are also the `.TLB` file written for server support.
//!
//! [`build_library`] turns a description of the project ([`Project`]) into the ordered list of
//! operations that create the library ([`LibraryCall`]).

mod build;
mod calls;
mod compat;
mod compat_build;
mod earlier;
mod member_compat;
mod members;
mod msft;
mod names;
mod project;
mod project_build;
mod signatures;

pub use build::{build_library, BuildError};
pub use calls::*;
pub use compat::*;
pub use compat_build::*;
pub use earlier::*;
pub use member_compat::*;
pub use msft::{write_msft, MsftError};
pub use project::*;
pub use project_build::*;
pub use signatures::*;
