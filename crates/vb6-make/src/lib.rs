//! Building a VB6 project into a program.
//!
//! * [`project_file`] — the project file's keys and values as the build reads them.
//! * [`project_writer`] — the project file written back from the project's settings.
//! * [`settings`] — the project settings that shape a build, with their defaults.
//! * [`options`] — the build options, and the conditions that reject a build.
//! * [`version`] — the version resource.
//! * [`icon`] — icon resources.
//! * [`user_resources`] — the resources of the project's compiled resource file.
//! * [`build`] — a project file on disk to a finished program.
//! * [`system`] — what a build takes from the machine it runs on.
//! * [`command`] — a command line build from start to exit code.

pub mod build;
#[cfg(windows)]
pub mod command;
pub mod forms;
pub mod icon;
pub mod options;
pub mod program;
pub mod project_file;
pub mod project_writer;
pub mod settings;
#[cfg(windows)]
pub mod system;
pub mod user_resources;
pub mod version;
