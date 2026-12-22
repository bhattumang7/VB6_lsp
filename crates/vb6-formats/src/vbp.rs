//! VBP Project File Parser
//!
//! Parses Visual Basic 6 project files (.vbp) to extract project structure.
//! VBP files are INI-style text files with key=value pairs.
//!
//! Supported features:
//! - Custom property sections ([MS Transaction Server], etc.)
//! - Strongly-typed properties (compilation, version info, threading)

use std::collections::HashMap;
use std::path::{Path, PathBuf};

use crate::encoding::VB6FileReader;

mod lines;
use lines::Entry;

/// A parsed VBP project file
#[derive(Debug, Clone)]
pub struct VbpFile {
    /// Project type (Exe, OleDll, Control, OleExe)
    pub project_type: ProjectType,

    /// Project name/title
    pub name: String,

    /// Standard modules (.bas files)
    pub modules: Vec<ProjectMember>,

    /// Class modules (.cls files)
    pub classes: Vec<ProjectMember>,

    /// Forms (.frm files)
    pub forms: Vec<ProjectMember>,

    /// User controls (.ctl files)
    pub user_controls: Vec<ProjectMember>,

    /// Property pages (.pag files)
    pub property_pages: Vec<ProjectMember>,

    /// User documents (.dob files)
    pub user_documents: Vec<ProjectMember>,

    /// Designers (.dsr files)
    pub designers: Vec<ProjectMember>,

    /// Related documents (not code, but tracked)
    pub related_documents: Vec<PathBuf>,

    /// Type library and subproject references (Reference= lines)
    pub references: Vec<TypeLibReference>,

    /// ActiveX/OCX object references (Object= lines)
    pub objects: Vec<ObjectReference>,

    /// Startup form or "Sub Main"
    pub startup: Option<String>,

    /// Output executable name
    pub exe_name: Option<String>,

    /// Version information
    pub version_info: VersionInfo,

    /// Compilation settings
    pub compilation: CompilationSettings,

    /// Threading model settings
    pub threading: ThreadingSettings,

    /// Compatibility settings
    pub compatibility: CompatibilitySettings,

    /// The settings and member entries before the first section, in the file's
    /// order: the setting's name and its value, or a member's path.
    pub entries: Vec<(String, String)>,

    /// Custom property sections (e.g., [MS Transaction Server]), in order. A name
    /// can stand more than once.
    pub custom_sections: Vec<VbpSection>,

    /// All raw key-value pairs (for properties we don't specifically handle)
    pub properties: HashMap<String, String>,

    /// What the file holds that stops a build. The rest of the file is still read.
    /// Empty when read for an editor.
    pub errors: Vec<VbpLoadError>,

    /// Lines with text that are passed over after a member entry, which happens
    /// when the file's line breaks are a single character. Empty when read for an
    /// editor, which reads every line.
    pub skipped_lines: Vec<usize>,
}

/// What a project file is read for, which decides how it divides into settings.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum VbpReading {
    /// As a build reads it, with what the build passes over and refuses.
    Build,
    /// Every line, for showing and analysing the project.
    Editor,
}

/// A `[name]` section and its keys and values, as written.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct VbpSection {
    pub name: String,
    pub entries: Vec<(String, String)>,
}

/// Something in a project file that stops a build.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct VbpLoadError {
    /// 1-based line in the project file.
    pub line: usize,
    pub kind: VbpLoadErrorKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum VbpLoadErrorKind {
    /// A setting whose name is not known, or the first line of a form file.
    UnknownSetting(String),
    /// A path that is too long, or a section that is not formed properly.
    BadFormat,
    /// A section heading whose name is empty or holds `[`.
    SectionName,
    /// A value the named setting cannot have.
    InvalidValue(&'static str),
}

impl VbpLoadError {
    /// The error number.
    pub fn number(&self) -> u32 {
        match self.kind {
            VbpLoadErrorKind::UnknownSetting(_) => 0x800a_c392,
            VbpLoadErrorKind::BadFormat => 0x800a_c38b,
            VbpLoadErrorKind::InvalidValue(_) => 0x800a_c38e,
            // Reported as a shortage of memory.
            VbpLoadErrorKind::SectionName => 0x8007_000e,
        }
    }
}

impl std::error::Error for VbpLoadError {}

impl std::fmt::Display for VbpLoadError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "project file line {}: ", self.line)?;
        match &self.kind {
            VbpLoadErrorKind::UnknownSetting(name) => write!(f, "unknown setting '{name}'"),
            VbpLoadErrorKind::BadFormat => f.write_str("the file is not formed properly"),
            VbpLoadErrorKind::SectionName => f.write_str("a section name cannot be used"),
            VbpLoadErrorKind::InvalidValue(key) => write!(f, "invalid value for '{key}'"),
        }
    }
}

/// A type library or subproject reference from a `Reference=` line
#[derive(Debug, Clone)]
pub enum TypeLibReference {
    /// A compiled type library: `*\G{GUID}#major.minor#lcid#path#description`
    Compiled {
        guid: String,
        major: u16,
        minor: u16,
        lcid: u32,
        path: PathBuf,
        description: String,
        /// 1-based line of the `Reference=` entry in the project file.
        line: usize,
    },
    /// A VBP subproject reference: `*\Apath.vbp` or bare path
    Subproject {
        path: PathBuf,
        /// 1-based line of the `Reference=` entry in the project file.
        line: usize,
    },
}

/// An ActiveX/OCX object reference from an `Object=` line
///
/// Format: `{GUID}#version#0; filename.ocx`
#[derive(Debug, Clone)]
pub struct ObjectReference {
    pub guid: String,
    pub version: String,
    pub filename: String,
    /// 1-based line of the `Object=` entry in the project file.
    pub line: usize,
}

/// Project member (module, class, form, etc.)
#[derive(Debug, Clone)]
pub struct ProjectMember {
    /// Logical name from the VBP (e.g. `modMain`, `clsDatabase`)
    pub name: String,
    /// Path relative to the VBP file (as written in the file)
    pub relative_path: PathBuf,
    /// Absolute path (resolved when VBP is parsed)
    pub absolute_path: PathBuf,
    /// 1-based line of the member's entry in the project file.
    pub line: usize,
}

/// Type of VB6 project
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ProjectType {
    /// Standard EXE
    #[default]
    Exe,
    /// ActiveX DLL
    OleDll,
    /// ActiveX EXE
    OleExe,
    /// ActiveX Control
    Control,
}

impl ProjectType {
    fn from_name(name: &str) -> Option<Self> {
        [
            ("Exe", ProjectType::Exe),
            ("OleExe", ProjectType::OleExe),
            ("OleDll", ProjectType::OleDll),
            ("Control", ProjectType::Control),
        ]
        .into_iter()
        .find_map(|(known, kind)| known.eq_ignore_ascii_case(name).then_some(kind))
    }
}

/// Version information for the project
#[derive(Debug, Clone, Default)]
pub struct VersionInfo {
    /// Major version number
    pub major: u16,
    /// Minor version number
    pub minor: u16,
    /// Revision number
    pub revision: u16,
    /// Auto-increment revision on each compile
    pub auto_increment: bool,
    /// Company name
    pub company_name: Option<String>,
    /// File description
    pub file_description: Option<String>,
    /// Legal copyright
    pub legal_copyright: Option<String>,
    /// Legal trademarks
    pub legal_trademarks: Option<String>,
    /// Product name
    pub product_name: Option<String>,
    /// Comments
    pub comments: Option<String>,
}

/// Compilation settings
#[derive(Debug, Clone, Default)]
pub struct CompilationSettings {
    /// Compilation type: PCode (-1) or NativeCode (0)
    pub compilation_type: CompilationType,
    /// Optimization type for native code
    pub optimization_type: OptimizationType,
    /// Favor Pentium Pro instructions
    pub favor_pentium_pro: bool,
    /// Create CodeView debug info
    pub code_view_debug_info: bool,
    /// Assume no aliasing
    pub no_aliasing: bool,
    /// Array bounds checking
    pub bounds_check: bool,
    /// Integer overflow checking
    pub overflow_check: bool,
    /// Floating point error checking
    pub floating_point_check: bool,
    /// Pentium FDIV bug checking
    pub fdiv_check: bool,
    /// Allow unrounded floating point operations
    pub unrounded_fp: bool,
    /// Conditional compilation arguments
    pub conditional_compile: Option<String>,
}

/// Compilation type
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CompilationType {
    /// P-Code (interpreted bytecode)
    #[default]
    PCode,
    /// Native code compilation
    NativeCode,
}

/// Optimization type for native code compilation
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum OptimizationType {
    /// No optimization
    None,
    /// Favor fast code (default)
    #[default]
    FavorFastCode,
    /// Favor small code
    FavorSmallCode,
}

/// Threading model settings
#[derive(Debug, Clone, Default)]
pub struct ThreadingSettings {
    /// Start mode (StandAlone or Automation)
    pub start_mode: StartMode,
    /// Unattended execution (no UI)
    pub unattended: bool,
    /// Retain DLL in memory
    pub retained: bool,
    /// Each object gets its own thread
    pub thread_per_object: bool,
    /// Maximum number of threads
    pub max_threads: u32,
    /// Threading model
    pub threading_model: ThreadingModel,
}

/// Start mode
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum StartMode {
    /// Stand-alone application
    #[default]
    StandAlone,
    /// ActiveX automation component
    Automation,
}

/// Threading model
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ThreadingModel {
    /// Single threaded
    SingleThreaded,
    /// Apartment threaded (default for VB6)
    #[default]
    ApartmentThreaded,
}

/// Compatibility settings
#[derive(Debug, Clone)]
pub struct CompatibilitySettings {
    /// Compatibility mode
    pub mode: CompatibilityMode,
    /// Path to compatible executable
    pub compatible_exe: Option<PathBuf>,
    /// The `CompatibleMode` setting as written; `None` when the file does not have it
    pub mode_setting: Option<String>,
    /// The `CompatibleEXE32` setting as written, which may be empty
    pub compatible_exe_setting: Option<String>,
    /// The `VersionCompatible32` setting as written
    pub version_compatible_setting: Option<String>,
    /// Upgrade ActiveX controls; on unless the file has `NoControlUpgrade`
    pub upgrade_controls: bool,
    /// Remove unused control info
    pub remove_unused_control_info: bool,
    /// Generate server support files
    pub server_support_files: bool,
}

impl Default for CompatibilitySettings {
    fn default() -> Self {
        CompatibilitySettings {
            mode: CompatibilityMode::default(),
            compatible_exe: None,
            mode_setting: None,
            compatible_exe_setting: None,
            version_compatible_setting: None,
            upgrade_controls: true,
            remove_unused_control_info: false,
            server_support_files: false,
        }
    }
}

/// Compatibility mode
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum CompatibilityMode {
    /// No compatibility - new GUIDs each compile
    #[default]
    NoCompatibility,
    /// Project compatibility - maintain type library ID
    Project,
    /// Binary compatibility - maintain class IDs
    Binary,
}

/// Error type for VBP parsing
#[derive(Debug, Clone)]
pub struct VbpParseError {
    pub message: String,
    pub line: Option<usize>,
}

impl std::fmt::Display for VbpParseError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self.line {
            Some(line) => write!(f, "VBP parse error at line {}: {}", line, self.message),
            None => write!(f, "VBP parse error: {}", self.message),
        }
    }
}

impl std::error::Error for VbpParseError {}

impl VbpFile {
    /// Parse a VBP file from its path
    ///
    /// Automatically detects encoding (UTF-8 or Windows-1252)
    pub fn parse(vbp_path: &Path, reading: VbpReading) -> Result<Self, VbpParseError> {
        let file_content = VB6FileReader::read_file(vbp_path).map_err(|e| VbpParseError {
            message: format!("Failed to read file: {}", e),
            line: None,
        })?;

        if file_content.had_errors {
            tracing::warn!(
                "VBP file {} had encoding errors (detected as {})",
                vbp_path.display(),
                file_content.encoding.name()
            );
        }

        Self::parse_content(vbp_path, &file_content.text, reading)
    }

    /// Parse VBP content (useful for testing)
    pub fn parse_content(
        vbp_path: &Path,
        content: &str,
        reading: VbpReading,
    ) -> Result<Self, VbpParseError> {
        Self::parse_content_in(vbp_path, content, reading, encoding_rs::WINDOWS_1252)
    }

    /// [`Self::parse_content`] for a project whose text is in `code_page`, which
    /// decides how much of a long section name or key is kept.
    pub fn parse_content_in(
        vbp_path: &Path,
        content: &str,
        reading: VbpReading,
        code_page: &'static encoding_rs::Encoding,
    ) -> Result<Self, VbpParseError> {
        let vbp_dir = vbp_path.parent().unwrap_or(Path::new("."));

        let mut vbp = VbpFile {
            project_type: ProjectType::default(),
            name: vbp_path
                .file_stem()
                .and_then(|s| s.to_str())
                .unwrap_or("Untitled")
                .to_string(),
            modules: Vec::new(),
            classes: Vec::new(),
            forms: Vec::new(),
            user_controls: Vec::new(),
            property_pages: Vec::new(),
            user_documents: Vec::new(),
            designers: Vec::new(),
            related_documents: Vec::new(),
            references: Vec::new(),
            objects: Vec::new(),
            startup: None,
            exe_name: None,
            version_info: VersionInfo::default(),
            compilation: CompilationSettings::default(),
            threading: ThreadingSettings {
                max_threads: 1,
                ..Default::default()
            },
            compatibility: CompatibilitySettings::default(),
            entries: Vec::new(),
            custom_sections: Vec::new(),
            properties: HashMap::new(),
            errors: Vec::new(),
            skipped_lines: Vec::new(),
        };

        let file = match reading {
            VbpReading::Build => lines::read(content, code_page),
            VbpReading::Editor => lines::read_every_line(content),
        };
        vbp.errors = file.errors;
        vbp.skipped_lines = file.skipped;
        // A setting written twice takes its last value.
        let mut settings = Settings::new();
        for entry in file.entries {
            match entry {
                Entry::Setting { key: "Reference", value, line } => {
                    vbp.entries.push(("Reference".to_string(), value.to_string()));
                    if let Some(r) = parse_reference(value, vbp_dir, line) {
                        vbp.references.push(r);
                    }
                }
                Entry::Setting { key, value, line } => {
                    vbp.entries.push((key.to_string(), value.to_string()));
                    settings.insert(key, (value, line));
                }
                Entry::Member { key, name, path, line } => {
                    vbp.add_member(key, name, &path, vbp_dir, line);
                    vbp.entries.push((key.to_string(), path));
                }
                Entry::Section { name } => {
                    let section = VbpSection { name: name.to_string(), entries: Vec::new() };
                    vbp.custom_sections.push(section);
                }
                Entry::SectionValue { key, value } => {
                    if let Some(section) = vbp.custom_sections.last_mut() {
                        section.entries.push((key.to_string(), value.to_string()));
                    }
                }
            }
        }
        vbp.apply_settings(&settings);
        vbp.compatibility.resolve_mode();
        match reading {
            VbpReading::Build => vbp.errors.sort_by_key(|error| error.line),
            VbpReading::Editor => vbp.errors.clear(),
        }
        Ok(vbp)
    }

    fn add_member(&mut self, key: &str, name: &str, path: &str, vbp_dir: &Path, line: usize) {
        let (members, extension) = match key {
            "Module" => (&mut self.modules, "bas"),
            "Class" => (&mut self.classes, "cls"),
            "Form" => (&mut self.forms, "frm"),
            "UserControl" => (&mut self.user_controls, "ctl"),
            "PropertyPage" => (&mut self.property_pages, "pag"),
            "UserDocument" => (&mut self.user_documents, "dob"),
            "Designer" => (&mut self.designers, "dsr"),
            "RelatedDoc" => return self.related_documents.push(vbp_dir.join(path)),
            "Object" => {
                if let Some(object) = parse_object(name, path, line) {
                    self.objects.push(object);
                }
                return;
            }
            _ => return,
        };
        members.push(parse_member(name, path, vbp_dir, extension, line));
    }

    /// Converts the settings' values. The order here does not depend on the file's.
    fn apply_settings(&mut self, settings: &Settings) {
        let mut invalid = Vec::new();
        let value = |key: &str| settings.get(key).map(|&(value, _)| value);
        let number = |key: &str| value(key).map(leading_number);
        let flag = |key: &str| number(key).is_some_and(|n| n != 0);
        let mut refuse = |key: &'static str| {
            if let Some(&(_, line)) = settings.get(key) {
                invalid.push(VbpLoadError { line, kind: VbpLoadErrorKind::InvalidValue(key) });
            }
        };

        if let Some(name) = value("Type") {
            match ProjectType::from_name(name) {
                Some(kind) => self.project_type = kind,
                None => refuse("Type"),
            }
        }
        if let Some(name) = value("Name") {
            self.name = name.to_string();
        }
        if let Some(startup) = value("Startup") {
            if !startup.is_empty() && !startup.eq_ignore_ascii_case("(None)") {
                self.startup = Some(startup.to_string());
            }
        }
        self.exe_name = value("ExeName32").map(str::to_string);

        let mut version_part = |key: &'static str, fallback: u16| match number(key) {
            None => 0,
            Some(n) => u16::try_from(n).ok().filter(|&n| n <= 9999).unwrap_or_else(|| {
                refuse(key);
                fallback
            }),
        };
        let text = |key: &str| value(key).map(str::to_string);
        self.version_info = VersionInfo {
            major: version_part("MajorVer", 1),
            minor: version_part("MinorVer", 0),
            revision: version_part("RevisionVer", 0),
            auto_increment: flag("AutoIncrementVer"),
            company_name: text("VersionCompanyName"),
            file_description: text("VersionFileDescription"),
            legal_copyright: text("VersionLegalCopyright"),
            legal_trademarks: text("VersionLegalTrademarks"),
            product_name: text("VersionProductName"),
            comments: text("VersionComments"),
        };

        let c = &mut self.compilation;
        if let Some(n) = number("CompilationType") {
            c.compilation_type = match n {
                0 => CompilationType::NativeCode,
                _ => CompilationType::PCode,
            };
        }
        if let Some(n) = number("OptimizationType") {
            c.optimization_type = match n {
                0 => OptimizationType::FavorFastCode,
                2 => OptimizationType::None,
                _ => OptimizationType::FavorSmallCode,
            };
        }
        c.favor_pentium_pro = flag("FavorPentiumPro(tm)");
        c.code_view_debug_info = flag("CodeViewDebugInfo");
        c.no_aliasing = flag("NoAliasing");
        c.bounds_check = flag("BoundsCheck");
        c.overflow_check = flag("OverflowCheck");
        c.floating_point_check = flag("FlPointCheck");
        c.fdiv_check = flag("FDIVCheck");
        c.unrounded_fp = flag("UnroundedFP");
        c.conditional_compile = value("CondComp").filter(|v| !v.is_empty()).map(str::to_string);

        match number("StartMode") {
            None | Some(0) => {}
            Some(1) => self.threading.start_mode = StartMode::Automation,
            Some(_) => refuse("StartMode"),
        }
        let unattended = flag("Unattended");
        let thread_per_object = flag("ThreadPerObject");
        let mut max_threads = number("MaxNumberOfThreads").map_or(1, |n| n as u32);
        if unattended && !thread_per_object && (max_threads == 0 || max_threads > 0x7fff) {
            refuse("MaxNumberOfThreads");
            max_threads = 1;
        }
        self.threading.unattended = unattended;
        self.threading.retained = unattended && flag("Retained");
        self.threading.thread_per_object = thread_per_object;
        self.threading.max_threads = max_threads;
        let may_be_apartment =
            matches!(self.project_type, ProjectType::OleDll | ProjectType::Control);
        match number("ThreadingModel") {
            None => {}
            Some(0) => self.threading.threading_model = ThreadingModel::SingleThreaded,
            Some(1) if may_be_apartment => {
                self.threading.threading_model = ThreadingModel::ApartmentThreaded
            }
            Some(_) => {
                refuse("ThreadingModel");
                self.threading.threading_model = ThreadingModel::SingleThreaded;
            }
        }
        if value("DllBaseAddress").is_some_and(|v| dll_base_address(v).is_none()) {
            refuse("DllBaseAddress");
        }

        let k = &mut self.compatibility;
        k.mode_setting = value("CompatibleMode").map(str::to_string);
        k.version_compatible_setting = value("VersionCompatible32").map(str::to_string);
        k.compatible_exe_setting = value("CompatibleEXE32").map(str::to_string);
        k.compatible_exe = value("CompatibleEXE32").filter(|v| !v.is_empty()).map(PathBuf::from);
        // Writing the setting at all turns the upgrade off.
        k.upgrade_controls = value("NoControlUpgrade").is_none();
        k.remove_unused_control_info = flag("RemoveUnusedControlInfo");
        k.server_support_files = flag("ServerSupportFiles");

        self.errors.append(&mut invalid);
        for (&key, &(value, _)) in settings {
            if !TYPED_KEYS.contains(&key) {
                self.properties.insert(key.to_string(), value.to_string());
            }
        }
    }

    /// Get all source file members (modules, classes, forms, controls, etc.)
    pub fn all_source_files(&self) -> impl Iterator<Item = &ProjectMember> {
        self.modules
            .iter()
            .chain(self.classes.iter())
            .chain(self.forms.iter())
            .chain(self.user_controls.iter())
            .chain(self.property_pages.iter())
            .chain(self.user_documents.iter())
            .chain(self.designers.iter())
    }

    /// Get only the compiled type library references (TLB/DLL, not subprojects)
    pub fn get_compiled_references(&self) -> Vec<&TypeLibReference> {
        self.references
            .iter()
            .filter(|r| matches!(r, TypeLibReference::Compiled { .. }))
            .collect()
    }

    /// Get only the subproject references (.vbp files)
    pub fn get_subproject_references(&self) -> Vec<&TypeLibReference> {
        self.references
            .iter()
            .filter(|r| matches!(r, TypeLibReference::Subproject { .. }))
            .collect()
    }

    /// Find a member (any kind) by its logical name (case-insensitive)
    #[allow(dead_code)]
    pub fn find_member_by_name(&self, name: &str) -> Option<&ProjectMember> {
        let lower = name.to_lowercase();
        self.all_source_files()
            .find(|m| m.name.to_lowercase() == lower)
    }

    /// Get a named custom section (e.g., "MS Transaction Server")
    pub fn get_custom_section(&self, name: &str) -> Option<&VbpSection> {
        self.custom_sections.iter().find(|s| s.name.eq_ignore_ascii_case(name))
    }
}

impl TypeLibReference {
    /// Return the GUID string if this is a compiled type library reference.
    pub fn uuid(&self) -> Option<&str> {
        match self {
            TypeLibReference::Compiled { guid, .. } => Some(guid.as_str()),
            TypeLibReference::Subproject { .. } => None,
        }
    }

    /// Human-readable description of the reference.
    pub fn description(&self) -> &str {
        match self {
            TypeLibReference::Compiled { description, .. } => description.as_str(),
            TypeLibReference::Subproject { path, .. } => {
                path.to_str().unwrap_or("<subproject>")
            }
        }
    }
}

/// The settings a project file can hold. Their names are matched ignoring case.
const KEYS: [&str; 72] = [
    "Form", "Reference", "VBX", "Module", "Class", "Designer", "UserControl", "PropertyPage",
    "UserDocument", "RelatedDoc", "Object", "Type", "StartMode", "Description", "ProjWinShow",
    "IconForm", "HelpFile", "Title", "MajorVer", "MinorVer", "RevisionVer", "AutoIncrementVer",
    "CondComp", "ServerSupportFiles", "DllRestrictions", "DllBaseAddress", "Name", "ID",
    "HelpContextID", "Startup", "RequireLicenseKey", "NoControlUpgrade", "CompilationType",
    "OptimizationType", "FavorPentiumPro(tm)", "CodeViewDebugInfo", "NoAliasing", "BoundsCheck",
    "OverflowCheck", "FlPointCheck", "FDIVCheck", "UnroundedFP", "Unattended", "Retained",
    "ThreadPerObject", "MaxNumberOfThreads", "ThreadingModel", "ExeName32", "Path32", "Command32",
    "ResFile32", "CompatibleEXE32", "VersionCompatible32", "CompatibleMode", "Command", "ExeName",
    "ResFile16", "CompatibleEXE", "Path", "VersionCompatible", "VersionComments",
    "VersionCompanyName", "VersionFileDescription", "VersionLegalCopyright",
    "VersionLegalTrademarks", "VersionProductName", "RemoveUnusedControlInfo",
    "DebugStartupOption", "DebugStartupComponent", "UseExistingBrowser", "ProjWinSize",
    "DontShowDAOWarning",
];

/// The settings held in fields of their own; `properties` has the others.
const TYPED_KEYS: [&str; 37] = [
    "Type", "Name", "Startup", "ExeName32", "MajorVer", "MinorVer", "RevisionVer",
    "AutoIncrementVer", "VersionCompanyName", "VersionFileDescription", "VersionLegalCopyright",
    "VersionLegalTrademarks", "VersionProductName", "VersionComments", "CompilationType",
    "OptimizationType", "FavorPentiumPro(tm)", "CodeViewDebugInfo", "NoAliasing", "BoundsCheck",
    "OverflowCheck", "FlPointCheck", "FDIVCheck", "UnroundedFP", "CondComp", "StartMode",
    "Unattended", "Retained", "ThreadPerObject", "MaxNumberOfThreads", "ThreadingModel",
    "CompatibleMode", "VersionCompatible32", "CompatibleEXE32", "NoControlUpgrade",
    "RemoveUnusedControlInfo", "ServerSupportFiles",
];

/// Each setting's last value and its line.
type Settings<'a> = HashMap<&'a str, (&'a str, usize)>;

/// A member from its entry's name and path.
fn parse_member(
    name: &str,
    path: &str,
    vbp_dir: &Path,
    default_ext: &str,
    line: usize,
) -> ProjectMember {
    let mut relative_path = PathBuf::from(path);
    if relative_path.extension().is_none() {
        relative_path.set_extension(default_ext);
    }
    let absolute_path = if relative_path.is_absolute() {
        relative_path.clone()
    } else {
        vbp_dir.join(&relative_path)
    };
    ProjectMember { name: name.to_string(), relative_path, absolute_path, line }
}

/// Parse a `Reference=` value into a [`TypeLibReference`]
fn parse_reference(value: &str, vbp_dir: &Path, line: usize) -> Option<TypeLibReference> {
    let value = value.strip_prefix(r"*\").unwrap_or(value);

    if let Some(rest) = value.strip_prefix('G') {
        // Compiled typelib: G{GUID}#major.minor#lcid#path#description
        let parts: Vec<&str> = rest.splitn(5, '#').collect();
        if parts.len() < 5 {
            return None;
        }
        let guid = parts[0].trim_matches(|c| c == '{' || c == '}').to_string();
        let ver: Vec<&str> = parts[1].split('.').collect();
        let major = ver.first().and_then(|v| v.parse().ok()).unwrap_or(0);
        let minor = ver.get(1).and_then(|v| v.parse().ok()).unwrap_or(0);
        let lcid = parts[2].parse().unwrap_or(0);
        let path = PathBuf::from(parts[3]);
        let description = parts[4].to_string();
        Some(TypeLibReference::Compiled { guid, major, minor, lcid, path, description, line })
    } else {
        // Subproject reference: A<path> or bare path
        let raw = value.strip_prefix('A').unwrap_or(value);
        let path = if Path::new(raw).is_absolute() {
            PathBuf::from(raw)
        } else {
            vbp_dir.join(raw)
        };
        Some(TypeLibReference::Subproject { path, line })
    }
}

/// An `Object=` entry: `{GUID}#version#flags` as its name, the file as its path.
fn parse_object(name: &str, path: &str, line: usize) -> Option<ObjectReference> {
    let mut parts = name.split('#');
    let guid = parts.next()?.trim().trim_matches(|c| c == '{' || c == '}').to_string();
    let version = parts.next()?.to_string();
    parts.next()?;
    Some(ObjectReference { guid, version, filename: path.to_string(), line })
}

/// A DLL base address: a non-zero multiple of 64K below 2G, written as a
/// decimal, `&H` or `&O` number. Blanks may lead and trail, and one `&` may
/// follow a digit.
pub fn dll_base_address(value: &str) -> Option<u32> {
    let address = integer_literal(value)?;
    (address & 0xffff == 0 && address > 0xffff && address < 0x7fff_0001).then_some(address)
}

fn integer_literal(value: &str) -> Option<u32> {
    const BLANKS: [char; 2] = [' ', '\t'];
    let value = value.trim_start_matches(BLANKS);
    let (radix, limit, negative, digits) = if let Some(rest) = value.strip_prefix('&') {
        let radix = match rest.chars().next()?.to_ascii_uppercase() {
            'H' => 16,
            'O' => 8,
            _ => return None,
        };
        (radix, u32::MAX, false, &rest[1..])
    } else if let Some(rest) = value.strip_prefix('-') {
        (10, 0x8000_0000, true, rest)
    } else {
        (10, 0x7fff_ffff, false, value)
    };
    let mut total: u32 = 0;
    let mut has_digit = false;
    let mut ended = false;
    let mut suffixed = false;
    for c in digits.chars() {
        let c = c.to_ascii_uppercase();
        if c.is_ascii_digit() || ('A'..='F').contains(&c) {
            if ended {
                return None;
            }
            let digit = c.to_digit(16).filter(|&d| d < radix)?;
            total = total.checked_mul(radix)?.checked_add(digit).filter(|&t| t <= limit)?;
            has_digit = true;
        } else if BLANKS.contains(&c) {
            ended |= has_digit;
        } else if c == '&' && has_digit && !ended && !suffixed {
            suffixed = true;
        } else {
            return None;
        }
    }
    Some(if negative { total.wrapping_neg() } else { total })
}

impl CompatibilitySettings {
    /// `CompatibleMode` 1 is project and 2 binary compatibility; any other number is none.
    /// A file without it asks for binary compatibility when it names a compatible file and has
    /// a `VersionCompatible32` other than zero, and for none otherwise.
    fn resolve_mode(&mut self) {
        let number = match (&self.mode_setting, &self.version_compatible_setting) {
            (Some(mode), _) => leading_number(mode),
            (None, Some(version))
                if self.compatible_exe_setting.is_some() && leading_number(version) != 0 =>
            {
                2
            }
            _ => 0,
        };
        self.mode = match number {
            1 => CompatibilityMode::Project,
            2 => CompatibilityMode::Binary,
            _ => CompatibilityMode::NoCompatibility,
        };
    }
}

/// The number at the start of a setting: blanks, a sign, then digits; 0 without digits.
fn leading_number(text: &str) -> i32 {
    let text = text.trim_start_matches([' ', '\t', '\n', '\r', '\x0b', '\x0c']);
    let (negative, digits) = match text.as_bytes().first() {
        Some(b'-') => (true, &text[1..]),
        Some(b'+') => (false, &text[1..]),
        _ => (false, text),
    };
    let value = digits
        .bytes()
        .take_while(u8::is_ascii_digit)
        .fold(0i32, |value, digit| {
            value.wrapping_mul(10).wrapping_add(i32::from(digit - b'0'))
        });
    if negative {
        value.wrapping_neg()
    } else {
        value
    }
}

#[cfg(test)]
#[path = "tests/vbp.rs"]
mod tests;
