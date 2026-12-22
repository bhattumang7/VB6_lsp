use std::fmt;
use std::io;

use crate::Ansi;

/// An external build tool.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Tool {
    CodeGenerator,
    Linker,
}

impl Tool {
    pub fn file_name(self) -> &'static str {
        match self {
            Tool::CodeGenerator => "C2.EXE",
            Tool::Linker => "LINK.EXE",
        }
    }
}

#[derive(Debug)]
pub enum ToolError {
    /// No file of that name is in the search directories.
    Missing { tool: String },
    /// The program was found but could not be started.
    Launch { program: String, error: io::Error },
    /// The program failed and said why. `output` is what it wrote to its
    /// standard output and error streams.
    Failed { tool: String, output: Ansi },
    /// The program failed without writing anything.
    Silent { tool: String },
    /// Setting up or talking to the process failed.
    Io(io::Error),
}

impl fmt::Display for ToolError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            ToolError::Missing { tool } => write!(f, "file not found: {tool}"),
            ToolError::Launch { program, .. } => write!(f, "cannot run {program}"),
            ToolError::Failed { tool, output } => {
                write!(f, "{tool} failed: {}", String::from_utf8_lossy(output))
            }
            ToolError::Silent { tool } => write!(f, "cannot run {tool}"),
            ToolError::Io(error) => error.fmt(f),
        }
    }
}

impl std::error::Error for ToolError {}

/// What goes into a response file: the linker's command line without the
/// leading `LINK `.
pub fn response_file_contents(command_line: &[u8]) -> &[u8] {
    command_line.get(b"LINK ".len()..).unwrap_or_default()
}

/// The linker's command line when its arguments are in a response file.
pub fn response_file_command_line(response_file: &[u8]) -> Ansi {
    [b"LINK @".as_slice(), response_file].concat()
}

#[cfg(windows)]
pub(crate) use windows::{os_string, to_ansi};
#[cfg(windows)]
pub use windows::{run_program, run_tool};

#[cfg(windows)]
mod windows {
    use std::ffi::{OsStr, OsString};
    use std::io::{self, Read, Write};
    use std::os::windows::ffi::{OsStrExt, OsStringExt};
    use std::os::windows::process::CommandExt;
    use std::path::{Path, PathBuf};
    use std::process::{Child, Command, Stdio};

    use super::{response_file_command_line, response_file_contents, Tool, ToolError};
    use crate::Ansi;

    const CREATE_NO_WINDOW: u32 = 0x0800_0000;
    const ERROR_INVALID_PARAMETER: i32 = 87;
    const ERROR_FILENAME_EXCED_RANGE: i32 = 206;
    const CP_ACP: u32 = 0;

    #[link(name = "kernel32")]
    extern "system" {
        fn MultiByteToWideChar(
            code_page: u32,
            flags: u32,
            bytes: *const u8,
            byte_count: i32,
            wide: *mut u16,
            wide_count: i32,
        ) -> i32;
        fn WideCharToMultiByte(
            code_page: u32,
            flags: u32,
            wide: *const u16,
            wide_count: i32,
            bytes: *mut u8,
            byte_count: i32,
            default_char: *const u8,
            used_default: *mut i32,
        ) -> i32;
        fn GetTempFileNameW(
            path: *const u16,
            prefix: *const u16,
            unique: u32,
            name: *mut u16,
        ) -> u32;
    }

    pub(crate) fn os_string(ansi: &[u8]) -> OsString {
        if ansi.is_empty() {
            return OsString::new();
        }
        let length = i32::try_from(ansi.len()).expect("string fits the system's length type");
        // A code page never needs more UTF-16 units than it has bytes.
        let mut wide = vec![0u16; ansi.len()];
        // SAFETY: both buffers are valid for the lengths passed.
        let written = unsafe {
            MultiByteToWideChar(CP_ACP, 0, ansi.as_ptr(), length, wide.as_mut_ptr(), length)
        };
        wide.truncate(usize::try_from(written).unwrap_or(0));
        OsString::from_wide(&wide)
    }

    pub(crate) fn to_ansi(text: &OsStr) -> Ansi {
        let wide: Vec<u16> = text.encode_wide().collect();
        if wide.is_empty() {
            return Ansi::new();
        }
        let length = i32::try_from(wide.len()).expect("string fits the system's length type");
        let mut bytes = vec![0u8; wide.len() * 4];
        let capacity = i32::try_from(bytes.len()).expect("string fits the system's length type");
        // SAFETY: both buffers are valid for the lengths passed.
        let written = unsafe {
            WideCharToMultiByte(
                CP_ACP,
                0,
                wide.as_ptr(),
                length,
                bytes.as_mut_ptr(),
                capacity,
                std::ptr::null(),
                std::ptr::null_mut(),
            )
        };
        bytes.truncate(usize::try_from(written).unwrap_or(0));
        bytes
    }

    /// Runs a build tool found in `search_path` (directories separated by `;`)
    /// and waits for it.
    pub fn run_tool(tool: Tool, search_path: &[u8], command_line: &[u8]) -> Result<(), ToolError> {
        run_program(tool.file_name(), search_path, command_line)
    }

    /// Runs `file_name` from `search_path` with `command_line`, whose first
    /// word stands for the program itself.
    pub fn run_program(
        file_name: &str,
        search_path: &[u8],
        command_line: &[u8],
    ) -> Result<(), ToolError> {
        let program = std::env::split_paths(&os_string(search_path))
            .map(|dir| dir.join(file_name))
            .find(|path| path.is_file())
            .ok_or_else(|| ToolError::Missing {
                tool: file_name.to_owned(),
            })?;

        let (mut reader, writer) = io::pipe().map_err(ToolError::Io)?;
        let errors = writer.try_clone().map_err(ToolError::Io)?;
        let mut child = start(&program, command_line, writer, errors)?;

        let mut output = Ansi::new();
        reader.read_to_end(&mut output).map_err(ToolError::Io)?;
        let status = child.wait().map_err(ToolError::Io)?;
        if status.success() {
            return Ok(());
        }
        if let Some(end) = output.iter().position(|&b| b == 0) {
            output.truncate(end);
        }
        let tool = file_name.to_owned();
        Err(if output.is_empty() {
            ToolError::Silent { tool }
        } else {
            ToolError::Failed { tool, output }
        })
    }

    /// Starts the program, moving the linker's arguments into a response file
    /// when the system rejects the command line as too long.
    fn start(
        program: &Path,
        command_line: &[u8],
        output: io::PipeWriter,
        errors: io::PipeWriter,
    ) -> Result<Child, ToolError> {
        let launch_error = |error| ToolError::Launch {
            program: program.display().to_string(),
            error,
        };
        let spawn = |line: &[u8]| -> io::Result<Child> {
            let arguments = line
                .iter()
                .position(|&b| b == b' ')
                .map_or(&line[..0], |space| &line[space + 1..]);
            Command::new(program)
                .raw_arg(os_string(arguments))
                .creation_flags(CREATE_NO_WINDOW)
                .stdin(Stdio::null())
                .stdout(output.try_clone()?)
                .stderr(errors.try_clone()?)
                .spawn()
        };

        let first = match spawn(command_line) {
            Ok(child) => return Ok(child),
            Err(error) => error,
        };
        let too_long = matches!(
            first.raw_os_error(),
            Some(ERROR_INVALID_PARAMETER | ERROR_FILENAME_EXCED_RANGE)
        );
        let is_linker = program.to_string_lossy().contains(Tool::Linker.file_name());
        if !(is_linker && too_long) {
            return Err(launch_error(first));
        }
        match write_response_file(response_file_contents(command_line)) {
            Some(file) => {
                let line = response_file_command_line(&to_ansi(file.as_os_str()));
                spawn(&line).map_err(launch_error)
            }
            None => Err(launch_error(first)),
        }
    }

    /// Writes a new temporary file, which is left in place.
    fn write_response_file(contents: &[u8]) -> Option<PathBuf> {
        let terminated = |text: &OsStr| -> Vec<u16> { text.encode_wide().chain([0]).collect() };
        let dir = terminated(std::env::temp_dir().as_os_str());
        let prefix = terminated(OsStr::new("LRP"));
        let mut name = [0u16; 260];
        // SAFETY: the inputs are terminated and the output has the size the
        // function requires.
        let unique =
            unsafe { GetTempFileNameW(dir.as_ptr(), prefix.as_ptr(), 0, name.as_mut_ptr()) };
        if unique == 0 {
            return None;
        }
        let end = name.iter().position(|&c| c == 0)?;
        let path = PathBuf::from(OsString::from_wide(&name[..end]));
        let mut file = std::fs::File::create(&path).ok()?;
        file.write_all(contents).ok()?;
        Some(path)
    }
}
