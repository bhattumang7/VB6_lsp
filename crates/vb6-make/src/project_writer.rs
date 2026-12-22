//! The project file as it is written back after a change to the project.
//!
//! The file is made anew from the project's settings, in a fixed order: it does
//! not keep comments, blank lines, the order of the settings or settings it
//! does not know. Only the order of the project's parts and the sections that
//! follow the settings are taken over.

use vb6_formats::vbp::ProjectType;

/// The most bytes one formatted line can have; what is beyond is lost, the line
/// end included.
const FORMATTED_LINE: usize = 1023;

/// The bytes a title keeps.
const TITLE_BYTES: usize = 39;

/// The bytes the command line arguments have room for.
const COMMAND_BYTES: usize = 256;

/// What follows a command line that fills its room.
const COMMAND_OVERRUN: [u8; 3] = [0x70, 0x95, 0x45];

/// The base address that is not written.
const DEFAULT_DLL_BASE: u32 = 0x1100_0000;

/// A part of the project, in the order the project holds them.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Part {
    /// A library reference, as the identifier of the loaded library with its
    /// path already made relative to the project.
    Reference(String),
    /// A control library, as its identifier and, for one in a file, the file name.
    Object { id: String, file: Option<String> },
    Module { name: String, path: String },
    Class { name: String, path: String },
    Form(String),
    Designer(String),
    UserControl(String),
    PropertyPage(String),
    UserDocument(String),
    RelatedDocument(String),
    ResourceFile(String),
}

/// What the debugger starts.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum DebugStartup {
    /// Nothing is written.
    Unset,
    /// Wait for a component to be created.
    Wait,
    /// A part of the project, by its name.
    Part(String),
    /// A program or a browser page; `None` when none was named.
    Target { option: u8, target: Option<String> },
}

/// A section after the settings, such as `[VBCompiler]`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SavedSection {
    pub name: String,
    pub entries: Vec<(String, String)>,
}

/// The settings of a project as it holds them.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SavedProject {
    pub kind: ProjectType,
    pub parts: Vec<Part>,
    /// The name of the form that gives the program its icon.
    pub icon_form: Option<String>,
    /// `None` for no startup object, otherwise `Sub Main` or a form's name.
    pub startup: Option<String>,
    pub help_file: String,
    pub require_license_key: bool,
    pub upgrade_controls: bool,
    pub title: String,
    /// The file name of the program; empty when none was set.
    pub exe_name: String,
    /// The directory of the program relative to the project; empty when it is
    /// the project's own.
    pub path: String,
    pub command_line: String,
    pub name: String,
    pub help_context: i32,
    pub description: String,
    pub compatible_mode: i32,
    /// The compatible program, relative to the project.
    pub compatible_exe: Option<String>,
    /// Written for binary compatibility only.
    pub version_compatible: bool,
    pub major: u32,
    pub minor: u32,
    pub revision: u32,
    pub auto_increment: bool,
    pub server_support_files: bool,
    pub dll_base_address: u32,
    /// Comments, company name, file description, copyright, trademarks, product name.
    pub version_strings: [String; 6],
    /// The conditional compilation constants.
    pub constants: String,
    pub p_code: bool,
    pub optimization: i32,
    /// Favor Pentium Pro, CodeView, no aliasing, bounds, overflow, floating
    /// point, FDIV and unrounded floating point, in that order.
    pub switches: [bool; 8],
    pub automation_start: bool,
    pub unattended: bool,
    pub retained: bool,
    pub thread_per_object: bool,
    pub max_threads: u32,
    pub threading_model: u32,
    pub remove_unused_control_info: bool,
    pub debug_startup: DebugStartup,
    pub use_existing_browser: bool,
    pub sections: Vec<SavedSection>,
}

struct Output<'a> {
    bytes: Vec<u8>,
    encode: &'a dyn Fn(&str) -> Vec<u8>,
}

impl Output<'_> {
    /// A line of limited length.
    fn line(&mut self, text: &str) {
        let mut line = (self.encode)(text);
        line.truncate(FORMATTED_LINE);
        self.bytes.extend(line);
    }

    fn setting(&mut self, key: &str, value: impl std::fmt::Display) {
        self.line(&format!("{key}={value}\r\n"));
    }

    fn quoted(&mut self, key: &str, value: &str) {
        self.line(&format!("{key}=\"{value}\"\r\n"));
    }

    /// A quoted value whose closing quote is added after the length limit.
    fn closed_after(&mut self, key: &str, value: &str) {
        self.line(&format!("{key}=\"{value}"));
        self.bytes.extend(b"\"\r\n");
    }

    fn flag(&mut self, key: &str, set: bool) {
        self.setting(key, -i32::from(set));
    }
}

impl SavedProject {
    /// Whether the classes of this kind of project are loaded into the client.
    fn in_process(&self) -> bool {
        matches!(self.kind, ProjectType::OleDll | ProjectType::Control)
    }

    fn title_bytes(&self, encode: &dyn Fn(&str) -> Vec<u8>) -> Vec<u8> {
        let mut kept = Vec::new();
        for character in self.title.chars() {
            let bytes = encode(character.encode_utf8(&mut [0; 4]));
            if kept.len() + bytes.len() > TITLE_BYTES {
                break;
            }
            kept.extend(bytes);
        }
        kept
    }

    /// The bytes of the project file; `encode` gives the bytes of the system's
    /// code page.
    pub fn write(&self, encode: &dyn Fn(&str) -> Vec<u8>) -> Vec<u8> {
        let mut out = Output { bytes: Vec::new(), encode };
        let kind = match self.kind {
            ProjectType::Exe => "Exe",
            ProjectType::OleExe => "OleExe",
            ProjectType::OleDll => "OleDll",
            ProjectType::Control => "Control",
        };
        out.setting("Type", kind);
        for part in &self.parts {
            match part {
                Part::Reference(id) => out.setting("Reference", id),
                Part::Object { id, file: None } => out.setting("Object", id),
                Part::Object { id, file: Some(file) } => {
                    out.setting("Object", format_args!("{id}; {file}"))
                }
                Part::Module { name, path } => out.setting("Module", format_args!("{name}; {path}")),
                Part::Class { name, path } => out.setting("Class", format_args!("{name}; {path}")),
                Part::Form(path) => out.setting("Form", path),
                Part::Designer(path) => out.setting("Designer", path),
                Part::UserControl(path) => out.setting("UserControl", path),
                Part::PropertyPage(path) => out.setting("PropertyPage", path),
                Part::UserDocument(path) => out.setting("UserDocument", path),
                Part::RelatedDocument(path) => out.setting("RelatedDoc", path),
                Part::ResourceFile(path) => out.quoted("ResFile32", path),
            }
        }
        if let Some(form) = &self.icon_form {
            out.quoted("IconForm", form);
        }
        out.quoted("Startup", self.startup.as_deref().unwrap_or("(None)"));
        if !self.help_file.is_empty() {
            out.quoted("HelpFile", &self.help_file);
        }
        if self.require_license_key {
            out.setting("RequireLicenseKey", 1);
        }
        if !self.upgrade_controls {
            out.setting("NoControlUpgrade", 1);
        }
        let title = self.title_bytes(encode);
        if !title.is_empty() {
            out.bytes.extend(b"Title=\"");
            out.bytes.extend(title);
            out.bytes.extend(b"\"\r\n");
        }
        if !self.exe_name.is_empty() {
            out.quoted("ExeName32", &self.exe_name);
            if !self.path.is_empty() {
                out.quoted("Path32", &self.path);
            }
        }
        let mut command = encode(&self.command_line);
        if command.len() >= COMMAND_BYTES {
            command.truncate(COMMAND_BYTES);
            command.extend(COMMAND_OVERRUN);
        }
        out.bytes.extend(b"Command32=\"");
        out.bytes.extend(command);
        out.bytes.extend(b"\"\r\n");
        out.closed_after("Name", &self.name);
        out.quoted("HelpContextID", &self.help_context.to_string());
        if !self.description.is_empty() {
            out.closed_after("Description", &self.description);
        }
        out.quoted("CompatibleMode", &self.compatible_mode.to_string());
        if let Some(path) = &self.compatible_exe {
            out.quoted("CompatibleEXE32", path);
        }
        if self.compatible_mode == 2 {
            out.quoted("VersionCompatible32", if self.version_compatible { "1" } else { "0" });
        }
        if (self.major, self.minor, self.revision) != (0, 0, 0) {
            out.setting("MajorVer", self.major);
            out.setting("MinorVer", self.minor);
            out.setting("RevisionVer", self.revision);
        }
        out.setting("AutoIncrementVer", u8::from(self.auto_increment));
        out.setting("ServerSupportFiles", u8::from(self.server_support_files));
        if self.dll_base_address != DEFAULT_DLL_BASE {
            out.setting("DllBaseAddress", format_args!("&H{:x}", self.dll_base_address));
        }
        let version_keys = [
            "VersionComments",
            "VersionCompanyName",
            "VersionFileDescription",
            "VersionLegalCopyright",
            "VersionLegalTrademarks",
            "VersionProductName",
        ];
        for (key, value) in version_keys.iter().zip(&self.version_strings) {
            if !value.is_empty() {
                out.closed_after(key, value);
            }
        }
        if !self.constants.is_empty() {
            out.bytes.extend(b"CondComp=\"");
            out.bytes.extend(encode(&self.constants));
            out.bytes.extend(b"\"\r\n");
        }
        out.flag("CompilationType", self.p_code);
        out.setting("OptimizationType", self.optimization);
        let switch_keys = [
            "FavorPentiumPro(tm)",
            "CodeViewDebugInfo",
            "NoAliasing",
            "BoundsCheck",
            "OverflowCheck",
            "FlPointCheck",
            "FDIVCheck",
            "UnroundedFP",
        ];
        for (key, set) in switch_keys.iter().zip(self.switches) {
            out.flag(key, set);
        }
        out.setting("StartMode", u8::from(self.automation_start));
        out.flag("Unattended", self.unattended);
        out.setting("Retained", u8::from(self.unattended && self.retained));
        out.flag("ThreadPerObject", self.thread_per_object);
        out.setting("MaxNumberOfThreads", self.max_threads as i32);
        let usual_model = u32::from(self.in_process() && self.unattended);
        if self.threading_model != usual_model {
            out.setting("ThreadingModel", self.threading_model as i32);
        }
        if !self.remove_unused_control_info {
            out.setting("RemoveUnusedControlInfo", 0);
        }
        match &self.debug_startup {
            DebugStartup::Unset => {}
            DebugStartup::Wait => out.setting("DebugStartupOption", 0),
            DebugStartup::Part(name) => {
                out.setting("DebugStartupOption", 1);
                out.setting("DebugStartupComponent", name);
            }
            DebugStartup::Target { option, target } => {
                out.setting("DebugStartupOption", option);
                out.setting("DebugStartupComponent", target.as_deref().unwrap_or("(null)"));
            }
        }
        if !self.use_existing_browser {
            out.bytes.extend(b"UseExistingBrowser=0\r\n");
        }
        for section in &self.sections {
            out.line(&format!("\r\n[{}]\r\n", section.name));
            for (key, value) in &section.entries {
                out.setting(key, value);
            }
        }
        out.bytes
    }
}

/// The most UTF-16 units a reference takes when its path is replaced by the
/// registered one; a longer one keeps its own path.
const REFERENCE_UNITS: usize = 259;

/// A `Reference=` value whose saved form is not implemented.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ReferenceError {
    /// A reference to another project.
    Project,
    /// A library path that is empty, names a drive without a directory, or has
    /// a name ending in a dot or a blank.
    Path,
}

/// The parts of `*\G{guid}#major.minor#lcid#path#description`.
struct Library<'a> {
    guid: String,
    major: u16,
    minor: u16,
    lcid: u32,
    path: &'a str,
    description: &'a str,
}

/// A hexadecimal field: blanks, a sign and `0x` may come first, an empty field
/// is zero and a value too large stays at the largest one.
fn hexadecimal(field: &str) -> Option<u32> {
    if field.is_empty() {
        return Some(0);
    }
    let text = field.trim_start_matches([' ', '\t', '\n', '\x0b', '\x0c', '\r']);
    let (negative, text) = match text.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, text.strip_prefix('+').unwrap_or(text)),
    };
    let digits = text.strip_prefix("0x").or_else(|| text.strip_prefix("0X")).unwrap_or(text);
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    let value = u32::from_str_radix(digits, 16).unwrap_or(u32::MAX);
    Some(if negative { value.wrapping_neg() } else { value })
}

/// A class identifier in braces, in upper case.
fn class_id(text: &str) -> Option<String> {
    let inner = text.strip_prefix('{')?.strip_suffix('}')?;
    let groups: Vec<&str> = inner.split('-').collect();
    let formed = groups.iter().map(|g| g.len()).eq([8, 4, 4, 4, 12])
        && groups.iter().all(|g| g.bytes().all(|b| b.is_ascii_hexdigit()));
    formed.then(|| text.to_ascii_uppercase())
}

fn library(value: &str) -> Option<Library<'_>> {
    let (guid, rest) = value.strip_prefix("*\\G")?.split_once('#')?;
    let (major, rest) = rest.split_once('.')?;
    let (minor, rest) = rest.split_once('#')?;
    let (lcid, rest) = rest.split_once('#')?;
    let (path, description) = rest.split_once('#')?;
    Some(Library {
        guid: class_id(guid)?,
        major: hexadecimal(major)? as u16,
        minor: hexadecimal(minor)? as u16,
        lcid: hexadecimal(lcid)?,
        path,
        description,
    })
}

/// The full form of `path` as seen from the directory `base`.
pub(crate) fn full_path(path: &str, base: &str) -> Result<String, ReferenceError> {
    let path = path.replace('/', "\\");
    let drive = path.as_bytes().get(1) == Some(&b':');
    if path.is_empty() || (drive && path.as_bytes().get(2) != Some(&b'\\')) {
        return Err(ReferenceError::Path);
    }
    let joined = if drive || path.starts_with("\\\\") {
        path
    } else if path.starts_with('\\') {
        format!("{}{path}", root(base))
    } else {
        format!("{}\\{path}", base.trim_end_matches('\\'))
    };
    let start = root(&joined);
    let mut names: Vec<&str> = Vec::new();
    for name in joined[start.len()..].split('\\') {
        match name {
            "" | "." => {}
            ".." => {
                names.pop();
            }
            _ if name.ends_with(['.', ' ']) => return Err(ReferenceError::Path),
            _ => names.push(name),
        }
    }
    Ok(format!("{start}\\{}", names.join("\\")))
}

/// A `Reference=` value as it is saved by a project in `directory` (a full
/// path) that is not part of a group.
///
/// `registered` gives the file of a registered library that can be loaded, by
/// identifier, version and language. That file takes the place of the value's
/// own unless both are written the same. A value that does not have the form of
/// a library reference is kept as it is.
pub fn reference_line(
    value: &str,
    directory: &str,
    registered: &dyn Fn(&str, u16, u16, u32) -> Option<String>,
) -> Result<String, ReferenceError> {
    if value.starts_with("*\\A") {
        return Err(ReferenceError::Project);
    }
    let Some(library) = library(value) else {
        return Ok(value.to_string());
    };
    let Library { guid, major, minor, lcid, path, description } = library;
    let line = |path: &str| format!("*\\G{guid}#{major:x}.{minor:x}#{lcid:x}#{path}#{description}");
    let own = full_path(path, directory)?;
    let chosen = match registered(&guid, major, minor, lcid) {
        Some(file) if file != own && line(&file).encode_utf16().count() <= REFERENCE_UNITS => file,
        _ => own,
    };
    Ok(line(&relative_path(&chosen, directory)))
}

/// `target` as it is written relative to the directory `base`; both are full
/// paths. A target that shares no directory with the base stays whole.
pub fn relative_path(target: &str, base: &str) -> String {
    let same = |a: char, b: char| a == b || a.to_lowercase().eq(b.to_lowercase());
    if !root(target).chars().map(|c| c.to_ascii_lowercase()).eq(root(base).chars().map(|c| c.to_ascii_lowercase())) {
        return target.to_string();
    }
    let target_chars: Vec<(usize, char)> = target.char_indices().collect();
    let base_chars: Vec<(usize, char)> = base.char_indices().collect();
    let common = target_chars
        .iter()
        .zip(&base_chars)
        .take_while(|((_, a), (_, b))| same(*a, *b))
        .count();
    let mut cut = target_chars[..common].iter().rposition(|&(_, c)| c == '\\');
    if common == base_chars.len() && target_chars.get(common).is_some_and(|&(_, c)| c == '\\') {
        cut = Some(common);
    }
    let Some(cut) = cut else {
        return target.to_string();
    };
    let rest: String = target_chars[cut + 1..].iter().map(|&(_, c)| c).collect();
    // Every directory of the base beyond the shared one is one step up.
    let base_ends_in_separator =
        common.checked_sub(1).and_then(|i| base_chars.get(i)).is_some_and(|&(_, c)| c == '\\');
    let mut position = cut + usize::from(base_ends_in_separator);
    let mut up = String::new();
    while position < base_chars.len() {
        up.push_str("..\\");
        position += 1;
        while position < base_chars.len() && base_chars[position].1 != '\\' {
            position += 1;
        }
    }
    up + &rest
}

/// The drive, or the server and share, a full path starts with.
fn root(path: &str) -> &str {
    match path.strip_prefix("\\\\") {
        Some(rest) => {
            let end = rest.match_indices('\\').nth(1).map_or(rest.len(), |(at, _)| at);
            &path[..end + 2]
        }
        None => path.find(':').map_or("", |at| &path[..=at]),
    }
}
