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

pub mod build;
pub mod forms;
pub mod icon;
pub mod options;
pub mod program;
pub mod project_file;
pub mod project_writer;
pub mod settings;
pub mod user_resources;
pub mod version;
