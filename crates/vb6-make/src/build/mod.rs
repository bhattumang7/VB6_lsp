//! A project file on disk to a finished program.
//!
//! Projects of standard modules compiled to p-code and started by `Sub Main`
//! are built. Every other part of a project is refused with an error naming it.

mod command_line;
mod error;
mod program;
mod project;

use std::fs::{self, OpenOptions};
use std::io::{self, Write};
use std::path::{Path, PathBuf};

use encoding_rs::Encoding;

pub use command_line::{parse_command_line, ArgumentError, CommandLine, CommandLineError, Mode};
pub use error::{BuildError, Unsupported};

use crate::options::{application_title, build_options, BuildEnvironment, Rejection, SourceFacts};
use crate::program::Language;
use crate::settings::{Edition, ProjectSettings, Startup};

/// Everything a build takes.
#[derive(Debug, Clone)]
pub struct BuildInput {
    /// The full path of the project file.
    pub project_path: PathBuf,
    pub environment: BuildEnvironment,
    /// The conditional compilation constants named on the command line.
    pub conditional_constants: Option<String>,
    /// The default application icon, as the content of an icon file.
    pub default_icon: Vec<u8>,
    pub language: Language,
    /// The code page of the project's files and of every name in the program.
    pub code_page: &'static Encoding,
    pub code_page_id: u16,
    pub lcid: u32,
    /// The language of the development environment, which the version
    /// resource is written in.
    pub environment_language: u16,
    /// The identifier made for this build, if one could be made.
    pub project_id: Option<[u8; 16]>,
    pub timestamp: u32,
}

/// Builds the program and returns the path it was written to.
pub fn build(input: &BuildInput) -> Result<PathBuf, BuildError> {
    if input.environment.edition == Edition::Unlicensed {
        return Err(BuildError::Rejected(Rejection::Unlicensed));
    }
    let project = project::Project::open(input)?;
    let settings = ProjectSettings::read(project.file.project_type, &project.text, input.environment.edition);
    project.check_parts(&settings, input.environment.edition)?;
    let modules = project.modules(input, &settings)?;

    // A failed look for `Sub Main` is reported after the other reasons to refuse.
    let lookup = match settings.startup {
        Startup::Nothing => Ok(None),
        Startup::SubMain | Startup::Form(_) => project::startup(&project.file.name, &modules),
    };
    let has_sub_main = !matches!(lookup, Ok(None));
    let facts = SourceFacts { has_sub_main, ..SourceFacts::default() };
    let options = build_options(&project.file, &input.project_path, &settings, &facts, &input.environment)
        .map_err(|error| BuildError::Write { path: input.project_path.clone(), error })?
        .map_err(BuildError::Rejected)?;
    // A project here has no forms, so a startup setting naming one names
    // nothing and the program starts with `Sub Main`.
    let sub_main = lookup?;
    let title = application_title(&input.project_path, &settings);
    let image = program::make(input, &project, &settings, &options, &title, &modules, sub_main)?;
    fs::write(&options.output, image)
        .map_err(|error| BuildError::Write { path: options.output.clone(), error })?;
    Ok(options.output)
}

/// Writes a failed build's message to the file named with `/out`, if the failure
/// has one. An existing file is written over from its start and keeps any bytes
/// past the new text.
pub fn write_log(path: &Path, error: &BuildError, code_page: &'static Encoding) -> io::Result<()> {
    let Some(message) = error.message() else {
        return Ok(());
    };
    let text = format!("\r\n{message}\r\n");
    let mut file = OpenOptions::new().write(true).create(true).truncate(false).open(path)?;
    file.write_all(&code_page.encode(&text).0)
}
