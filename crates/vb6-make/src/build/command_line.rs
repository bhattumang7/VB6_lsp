//! The command line, as far as building goes.

use encoding_rs::Encoding;

use crate::settings::Edition;

/// The longest output name taken from the command line.
const OUTPUT_NAME_LIMIT: usize = 0x104;

/// The most bytes of the project's name that are used.
const PROJECT_NAME_LIMIT: usize = 0x103;
const PROJECT_EXTENSION: &str = ".vbp";

/// The file a project named on the command line is read from: a name with no
/// dot after its last separator, or after its drive, gets `.vbp`.
pub fn project_file_name(name: &str, code_page: &'static Encoding) -> String {
    let mut bytes = 0;
    let end = name.char_indices().find_map(|(at, c)| {
        let size = code_page.encode(c.encode_utf8(&mut [0; 4])).0.len();
        let start = bytes;
        bytes += size;
        if bytes <= PROJECT_NAME_LIMIT {
            None
        } else if start == PROJECT_NAME_LIMIT {
            Some(at)
        } else {
            unimplemented!("a project name cut inside a double-byte character")
        }
    });
    let name = &name[..end.unwrap_or(name.len())];
    let mut characters = name.chars();
    let path = match (characters.next(), characters.next()) {
        (Some(_), Some(':')) => characters.as_str(),
        _ => name,
    };
    let file = path.rsplit(['\\', '/']).next().unwrap_or(path);
    if file.contains('.') {
        name.to_owned()
    } else {
        format!("{name}{PROJECT_EXTENSION}")
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Mode {
    Run,
    RunExit,
    Make,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct CommandLine {
    pub project: Option<String>,
    /// The second file name of a `/make`.
    pub output_name: Option<String>,
    pub mode: Option<Mode>,
    pub make_dll: bool,
    pub conditional_constants: Option<String>,
    /// `/out`: where messages go. Kept only with a mode.
    pub log_file: Option<String>,
    /// `/outdir`: kept only with a mode.
    pub output_directory: Option<String>,
    /// Everything after `/c` or `/cmd`.
    pub command: Option<String>,
    /// `/?` or `/help`: nothing else is done.
    pub help: bool,
    /// Arguments reported as invalid; reading goes on past them.
    pub invalid: Vec<ArgumentError>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ArgumentError(pub String);

impl ArgumentError {
    pub fn message(&self) -> String {
        format!("Invalid command line argument '{}'.", self.0)
    }
}

/// A mode was named without a project.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct CommandLineError;

impl CommandLineError {
    pub const MESSAGE: &'static str = "This command line argument requires a project, but none was specified.";
}

fn is_blank(c: char) -> bool {
    c <= ' '
}

/// Splits off a word that ends at a blank, and the blank.
fn word(text: &str) -> (&str, &str) {
    match text.find(is_blank) {
        Some(at) => (&text[..at], &text[at + 1..]),
        None => (text, ""),
    }
}

/// The value of `/out` and `/outdir`, which may be quoted.
fn value(text: &str) -> (Option<String>, &str) {
    let text = text.trim_start_matches(is_blank);
    let (quoted, text) = text.strip_prefix('"').map_or((false, text), |rest| (true, rest));
    let end = text.find(|c| c == '"' || (!quoted && is_blank(c))).unwrap_or(text.len());
    let mut rest = text[end..].chars();
    rest.next();
    ((!text.is_empty()).then(|| text[..end].to_owned()), rest.as_str())
}

/// Reads the arguments that follow the program's name.
pub fn parse_command_line(line: &str, edition: Edition) -> Result<CommandLine, CommandLineError> {
    let mut result = CommandLine::default();
    let mut log_file = None;
    let mut output_directory = None;
    let mut rest = line.trim_start_matches(is_blank);
    while let Some(first) = rest.chars().next() {
        let after = &rest[first.len_utf8()..];
        if first == '-' || first == '/' {
            if after.starts_with(['d', 'D']) {
                if result.conditional_constants.is_none() {
                    let text = after[1..].trim_start_matches(is_blank);
                    if text.is_empty() || text.starts_with(['/', '-']) {
                        result.conditional_constants = Some(String::new());
                        rest = text;
                    } else {
                        let (constants, tail) = word(text);
                        result.conditional_constants = Some(constants.to_owned());
                        rest = tail;
                    }
                } else {
                    result.invalid.push(ArgumentError(after.to_owned()));
                    rest = &after[1..];
                }
            } else {
                let (switch, tail) = word(after);
                rest = tail;
                let is = |names: &[&str]| names.iter().any(|n| switch.eq_ignore_ascii_case(n));
                let free = result.mode.is_none();
                if free && is(&["m", "make"]) {
                    result.mode = Some(Mode::Make);
                } else if free && is(&["r", "run"]) {
                    result.mode = Some(Mode::Run);
                } else if free && is(&["runexit"]) {
                    result.mode = Some(Mode::RunExit);
                } else if free && is(&["l", "makedll"]) && edition > Edition::Learning {
                    result.mode = Some(Mode::Make);
                    result.make_dll = true;
                } else if is(&["out"]) {
                    (log_file, rest) = value(rest);
                } else if is(&["outdir"]) {
                    (output_directory, rest) = value(rest);
                } else if is(&["?", "help"]) {
                    return Ok(CommandLine { help: true, ..CommandLine::default() });
                } else if is(&["c", "cmd"]) {
                    result.command = Some(rest.to_owned());
                    break;
                } else {
                    result.invalid.push(ArgumentError(switch.to_owned()));
                }
            }
        } else if !is_blank(first) {
            let quoted = first == '"';
            let text = if quoted { after } else { rest };
            let skip = if quoted { 0 } else { first.len_utf8() };
            let end = text[skip..]
                .find(|c| c == '"' || (!quoted && is_blank(c)))
                .map_or(text.len(), |at| at + skip);
            let token = &text[..end];
            let mut tail = text[end..].chars();
            tail.next();
            rest = tail.as_str();
            if result.project.is_none() {
                result.project = Some(token.to_owned());
            } else if result.mode == Some(Mode::Make)
                && result.output_name.is_none()
                && token.len() <= OUTPUT_NAME_LIMIT
            {
                result.output_name = Some(token.to_owned());
            } else {
                result.invalid.push(ArgumentError(token.to_owned()));
            }
        } else {
            rest = after;
        }
        rest = rest.trim_start_matches(is_blank);
    }
    if result.mode.is_some() {
        if result.project.is_none() {
            return Err(CommandLineError);
        }
        result.log_file = log_file;
        result.output_directory = output_directory;
    }
    Ok(result)
}
