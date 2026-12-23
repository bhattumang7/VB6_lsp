//! A project file on disk to a finished program.
//!
//! Projects of standard modules compiled to p-code and started by `Sub Main`
//! are built, and ActiveX DLLs of one public `MultiUse` class without
//! code. Every other part of a project is refused with an error naming it.

mod binding;
mod command_line;
mod compatibility;
mod error;
mod program;
mod project;
mod save;
mod link_program;
mod public_items;
mod type_library;
mod dll;

use std::fs::{self, OpenOptions};
use std::io::{self, Write};
use std::path::{Path, PathBuf};

use encoding_rs::Encoding;
use vb6_compile::CompileError;
use vb6_formats::vbp::ProjectType;

pub use binding::{bind_program, ImportSearch};
pub use command_line::{
    parse_command_line, project_file_name, ArgumentError, CommandLine, CommandLineError, Mode,
};
pub use error::{BuildError, Unsupported};
pub use type_library::{
    add_type_library, plain_class_library, LibraryClass, LibraryProject, PlainLibrary, PlainLibraryError,
};

use crate::options::{application_title, build_options, output_path, BuildEnvironment, Rejection, SourceFacts};
use crate::program::Language;
use crate::project_writer::SavedProject;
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
    /// The default locale of the user building, which decides how names compare.
    pub lcid: u32,
    /// The language of the development environment, which the version
    /// resource is written in.
    pub environment_language: u16,
    /// The identifier made for this build, if one could be made.
    pub project_id: Option<[u8; 16]>,
    /// The identifier made for the project's type library, if one could be made.
    pub library_id: Option<[u8; 16]>,
    /// Makes a new identifier, if one can be made; a class module needs two.
    pub new_identifier: fn() -> Option<[u8; 16]>,
    pub timestamp: u32,
}

/// What a build did.
#[derive(Debug)]
pub struct BuildReport {
    /// The path the program was written to.
    pub result: Result<PathBuf, BuildError>,
    /// Why the project file, due to be saved, could not be.
    pub save_error: Option<io::Error>,
}

/// Builds the program and returns the path it was written to.
pub fn build(input: &BuildInput) -> Result<PathBuf, BuildError> {
    build_reporting(input).result
}

/// Builds the program. A project that increments its revision is saved once
/// the build has got as far as its startup object, whether or not it then
/// succeeds; the revision rises only if it does. A project file that is read
/// only is left as it is.
pub fn build_reporting(input: &BuildInput) -> BuildReport {
    let mut saved = None;
    let result = make(input, &mut saved);
    let save_error = saved
        .and_then(|project| save::save(input, project, result.is_ok()).err());
    BuildReport { result, save_error }
}

/// Whether a build that failed this way had got as far as the startup object.
fn reached_compile(error: &BuildError) -> bool {
    match error {
        BuildError::Rejected(rejection) => matches!(
            rejection,
            Rejection::MissingStartup | Rejection::MissingSubMain | Rejection::OutputNameTaken(_)
        ),
        BuildError::Unsupported { .. }
        | BuildError::Read { .. }
        | BuildError::ConditionalConstants
        | BuildError::Resources(_)
        | BuildError::Icon(_)
        | BuildError::TypeLibrary(_) => false,
        BuildError::MainNameTaken
        | BuildError::InvalidUseOfProperty
        | BuildError::AmbiguousName(_)
        | BuildError::Source { .. }
        | BuildError::Compile(_)
        | BuildError::Link(_)
        | BuildError::Bind(_)
        | BuildError::ObjectName(_)
        | BuildError::Name(_)
        | BuildError::NoIdentifier
        | BuildError::Write { .. } => true,
    }
}

/// The build itself; `saved` is left holding the project to save, if any.
fn make(input: &BuildInput, saved: &mut Option<SavedProject>) -> Result<PathBuf, BuildError> {
    if input.environment.edition == Edition::Unlicensed {
        return Err(BuildError::Rejected(Rejection::Unlicensed));
    }
    let project = project::Project::open(input)?;
    let directory = input.project_path.parent().unwrap_or(Path::new(""));
    let compatible =
        compatibility::check(&project.file.compatibility, directory, project.file.project_type)?;
    let settings = ProjectSettings::read(project.file.project_type, &project.text, input.environment.edition);
    project.check_parts(&settings, input.environment.edition)?;
    let to_save = if settings.version.auto_increment {
        Some(save::saved_project(input, &project, &settings)?)
    } else {
        None
    };
    let project::Modules { modules, errors } = project.modules(input, &settings)?;

    // A failed look for `Sub Main` is reported after the other reasons to refuse.
    let lookup = match settings.startup {
        Startup::Nothing => Ok(None),
        Startup::SubMain | Startup::Form(_) => project::startup(&project.file.name, &modules),
    };
    let has_sub_main = !matches!(lookup, Ok(None));
    let kind = project.file.project_type;
    // What a control project offers is its user controls, which are refused above.
    let has_creatable_component =
        kind != ProjectType::Control && modules.iter().any(dll::is_creatable_component);
    let has_public_object = modules
        .iter()
        .any(|m| m.class && public_items::is_public_class(&m.context, &m.arena, &m.top));
    let facts = SourceFacts {
        has_sub_main,
        has_creatable_component,
        has_public_object,
        ..SourceFacts::default()
    };
    let mut to_save = to_save.map(|to_save| save::with_modules(to_save, &project, &modules));
    let options = build_options(&project.file, &input.project_path, &settings, &facts, &input.environment)
        .map_err(|error| BuildError::Write { path: input.project_path.clone(), error })?
        .map_err(BuildError::Rejected);
    if options.as_ref().map_or_else(reached_compile, |_| true) {
        *saved = to_save.take();
    }
    let options = options?;
    // A project here has no forms, so a startup setting naming one names
    // nothing and the program starts with `Sub Main`.
    let sub_main = lookup?;
    if let Some(errors) = errors {
        return Err(errors);
    }
    let title = application_title(&input.project_path, &settings, input.code_page);
    let files = program::make(
        input,
        &project,
        &settings,
        &options,
        &title,
        &modules,
        sub_main,
        compatible.as_ref(),
    )?;
    for file in files {
        fs::write(&file.path, &file.data)
            .map_err(|error| BuildError::Write { path: file.path.clone(), error })?;
    }
    Ok(options.output)
}

/// The file name of the program the project builds, which the log names it by.
/// `None` if the project cannot be read.
pub fn output_name(input: &BuildInput) -> Option<String> {
    let project = project::Project::open(input).ok()?;
    let kind = project.file.project_type;
    let settings = ProjectSettings::read(kind, &project.text, input.environment.edition);
    let output = output_path(kind, &input.project_path, &settings, &input.environment).ok()?;
    Some(output.file_name()?.to_string_lossy().into_owned())
}

/// Writes what a command line build reports to the file named with `/out`: the
/// failure's message if it has one, then whether the program named `output_name`
/// was built. An existing file is written over from its start and keeps any
/// bytes past the new text.
///
/// The line reporting an error in a module's code is not implemented: for such a
/// failure nothing is written and the error's kind is
/// [`io::ErrorKind::Unsupported`].
pub fn write_log(
    path: &Path,
    output_name: Option<&str>,
    result: Result<(), &BuildError>,
    code_page: &'static Encoding,
) -> io::Result<()> {
    if let Err(
        BuildError::Source { .. }
        | BuildError::Compile(
            CompileError::AmbiguousName { .. }
            | CompileError::Binding { .. }
            | CompileError::Lower { .. },
        ),
    ) = result
    {
        return Err(io::Error::new(
            io::ErrorKind::Unsupported,
            "not implemented: the log line of an error in a module's code",
        ));
    }
    let mut text = String::new();
    if let Some(message) = result.err().and_then(BuildError::message) {
        text.push_str("\r\n");
        text.push_str(&message);
    }
    if let Some(name) = output_name {
        let outcome = if result.is_ok() { "succeeded" } else { "failed" };
        text.push_str(&format!("\r\nBuild of '{name}' {outcome}."));
    }
    text.push_str("\r\n");
    let mut file = OpenOptions::new().write(true).create(true).truncate(false).open(path)?;
    file.write_all(&code_page.encode(&text).0)
}
