//! Command lines and launching of the external build tools.
//!
//! Paths and command lines are byte strings in the system ANSI code page, the
//! form the tools receive them in; every length limit counts bytes.

mod compile;
mod host;
mod launch;
mod link;
mod naming;
mod options;
mod session;

pub use compile::{
    c2_command_line, code_generation_flags, intermediate_files, intermediate_number_base,
    intermediate_prefix, C2SwitchesTooLong, CompileJob, EmitError, IntermediateEmitter,
    IntermediateJob, MissingEmitter, DEFAULT_SOURCE_NAME, INTERMEDIATE_EXTENSIONS,
};
pub use host::BuildHost;
#[cfg(windows)]
pub use host::SystemHost;
pub use launch::{response_file_command_line, response_file_contents, Tool, ToolError};
#[cfg(windows)]
pub use launch::{run_program, run_tool};
pub use link::{link_command_line, ProgramWriter};
pub use naming::{object_file_name, FullPath, ObjectNameError};
pub use options::{BuildOptions, Optimization, Version};
pub use session::{BuildError, BuildSession, ModuleSource};

/// A path, switch string or command line in the ANSI code page.
pub type Ansi = Vec<u8>;
