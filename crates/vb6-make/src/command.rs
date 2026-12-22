//! A command line build from the arguments to the exit code.

use std::io::Write;
use std::path::{Path, PathBuf};

use crate::build::{
    bind_program, build_reporting, output_name, parse_command_line, project_file_name, write_log,
    BuildError, BuildInput, CommandLine, Mode,
};
use crate::options::BuildEnvironment;
use crate::system::{self, SystemError};

pub const SUCCESS: u8 = 0;
pub const FAILURE: u8 = 1;

/// Everything a build takes, read from the machine.
pub fn build_input(command: &CommandLine, project: &str) -> Result<BuildInput, SystemError> {
    let edition = system::edition()?;
    let directory = system::installation_directory()?;
    let (code_page, code_page_id) = system::code_page()?;
    let (language, environment_language) = system::languages(&directory)?;
    let project = project_file_name(project, code_page);
    // A path that cannot be made full is left to fail where it is read.
    let project_path = std::path::absolute(&project).unwrap_or_else(|_| PathBuf::from(&project));
    Ok(BuildInput {
        project_path,
        environment: BuildEnvironment {
            edition,
            requested_output: command.output_name.clone(),
            output_directory: command.output_directory.as_deref().map(PathBuf::from),
            product_directory: directory.clone(),
        },
        conditional_constants: command.conditional_constants.clone(),
        default_icon: system::default_icon(&directory)?,
        language,
        code_page,
        code_page_id,
        lcid: system::user_locale(),
        environment_language,
        project_id: system::new_identifier(),
        library_id: system::new_identifier(),
        new_identifier: system::new_identifier,
        timestamp: system::timestamp(),
    })
}

/// Runs the command line `line`, the arguments after the program's name, and
/// gives the exit code. What no log takes is written to `errors`.
pub fn run(line: &[u8], errors: &mut dyn Write) -> u8 {
    let mut say = |text: &str| {
        // There is nowhere left to report a failure to report.
        let _ = writeln!(errors, "{text}");
    };
    let decoded = match system::code_page() {
        Ok((code_page, _)) => code_page.decode_without_bom_handling(line).0.into_owned(),
        Err(error) => {
            say(&error.to_string());
            return FAILURE;
        }
    };
    let edition = match system::edition() {
        Ok(edition) => edition,
        Err(error) => {
            say(&error.to_string());
            return FAILURE;
        }
    };
    let command = match parse_command_line(&decoded, edition) {
        Ok(command) => command,
        Err(_) => {
            say(crate::build::CommandLineError::MESSAGE);
            return FAILURE;
        }
    };
    for argument in &command.invalid {
        say(&argument.message());
    }
    if command.help {
        say("not supported yet: the usage text");
        return FAILURE;
    }
    let project = match (command.mode, &command.project) {
        (Some(Mode::Make), Some(project)) if !command.make_dll => project,
        (Some(Mode::Make), _) => {
            say("not supported yet: /makedll");
            return FAILURE;
        }
        _ => {
            say("not supported: only /make builds, nothing runs or opens a project");
            return FAILURE;
        }
    };
    let input = match build_input(&command, project) {
        Ok(input) => input,
        Err(error) => {
            say(&error.to_string());
            return FAILURE;
        }
    };

    let report = build_reporting(&input);
    let result = report.result.and_then(|output| {
        let search = system::import_search(&input.environment.product_directory, input.code_page)
            .map_err(|error| BuildError::Read {
                path: output.clone(),
                error: std::io::Error::other(error),
            })?;
        bind_program(&output, &search)
    });
    if let Some(error) = report.save_error {
        say(&format!("cannot save {}: {error}", input.project_path.display()));
    }
    let status = if result.is_ok() { SUCCESS } else { FAILURE };
    let log = command.log_file.as_deref().map(Path::new);
    let logged = log.map(|log| {
        let name = output_name(&input);
        write_log(log, name.as_deref(), result.as_ref().map(|_| ()), input.code_page)
    });
    // A failure whose text the log does not take is still told.
    if let Err(error) = &result {
        if !matches!(logged, Some(Ok(()))) || error.message().is_none() {
            say(&error.to_string());
        }
    }
    if let Some(Err(error)) = logged {
        say(&format!("cannot write the log: {error}"));
        return FAILURE;
    }
    status
}
