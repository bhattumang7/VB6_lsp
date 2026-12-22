//! The project settings that shape a build.

use vb6_formats::vbp::ProjectType;

use crate::project_file::ProjectText;

/// The installed edition of the product.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum Edition {
    /// No licensed edition: nothing can be built.
    Unlicensed,
    /// Builds p-code only.
    Learning,
    Professional,
    Enterprise,
}

impl Edition {
    pub fn compiles_native_code(self) -> bool {
        self > Edition::Learning
    }
}

/// Whether the project builds a library loaded into its client's process.
pub fn is_in_process(kind: ProjectType) -> bool {
    matches!(kind, ProjectType::OleDll | ProjectType::Control)
}

/// The extension of the program a project type builds.
pub fn extension(kind: ProjectType) -> &'static str {
    match kind {
        ProjectType::Exe | ProjectType::OleExe => "exe",
        ProjectType::OleDll => "dll",
        ProjectType::Control => "ocx",
    }
}

/// What a project starts with.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Startup {
    Nothing,
    SubMain,
    /// A form, by name. Only a standard program can start with one.
    Form(String),
}

/// Version numbers; each is between 0 and 9999.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct VersionNumbers {
    pub major: u32,
    pub minor: u32,
    pub revision: u32,
    pub auto_increment: bool,
}

impl VersionNumbers {
    /// The revision the project holds after a successful build.
    pub fn revision_after_build(&self) -> u32 {
        if self.auto_increment && self.revision != 9999 {
            self.revision + 1
        } else {
            self.revision
        }
    }
}

/// Code generation switches; they only matter for native code.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct NativeSwitches {
    pub favor_pentium_pro: bool,
    pub code_view_debug_info: bool,
    pub no_aliasing: bool,
    /// Removes array bounds checks.
    pub bounds_check: bool,
    /// Removes integer overflow checks.
    pub overflow_check: bool,
    /// Removes floating point error checks.
    pub floating_point_check: bool,
    /// Removes the Pentium FDIV check.
    pub fdiv_check: bool,
    pub unrounded_fp: bool,
}

/// What the optimisation setting asks the code generator to favour.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Optimization {
    Speed,
    Size,
    Off,
}

/// The settings of a loaded project, with defaults and range corrections applied.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ProjectSettings {
    pub native_code: bool,
    pub optimization: Optimization,
    pub switches: NativeSwitches,
    pub unattended: bool,
    pub retained: bool,
    /// Whether the classes of the program ask for a license key.
    pub require_license_key: bool,
    pub thread_per_object: bool,
    pub max_threads: u32,
    /// Apartment threading; otherwise single threaded.
    pub apartment_threaded: bool,
    pub dll_base_address: u32,
    pub server_support_files: bool,
    pub startup: Startup,
    pub version: VersionNumbers,
    /// Comments, company name, file description, copyright, trademarks, product name.
    pub version_strings: [String; 6],
    /// The `Title` setting, at most 39 characters; empty when absent.
    pub title: String,
    pub exe_name: String,
    pub path: String,
    pub resource_file: Option<String>,
    pub c2_switches: Option<String>,
    pub link_switches: Option<String>,
}

const DEFAULT_DLL_BASE: u32 = 0x1100_0000;

/// The longest title or project name the build keeps.
pub const TITLE_LENGTH: usize = 39;

impl ProjectSettings {
    pub fn read(kind: ProjectType, text: &ProjectText, edition: Edition) -> Self {
        let string = |key: &str| text.value(key).unwrap_or("").to_string();
        let number = |key: &str| text.value(key).map(leading_number);
        let flag = |key: &str| number(key).is_some_and(|n| n != 0);
        let version_part = |key: &str, default: i32, fallback: u32| {
            let n = number(key).unwrap_or(default);
            u32::try_from(n).ok().filter(|&n| n <= 9999).unwrap_or(fallback)
        };
        let in_process = is_in_process(kind);
        let unattended = flag("Unattended");
        let thread_per_object = flag("ThreadPerObject");
        let mut max_threads = number("MaxNumberOfThreads").map_or(1, |n| n as u32);
        if unattended && !thread_per_object && (max_threads == 0 || max_threads > 0x7fff) {
            max_threads = 1;
        }
        let apartment_threaded = match number("ThreadingModel") {
            // The value 255 stands for "not set".
            None | Some(255) => in_process && unattended,
            Some(n) => n == 1 && in_process,
        };
        let startup = match text.value("Startup") {
            Some(v) if v.eq_ignore_ascii_case("(None)") && kind != ProjectType::Exe => Startup::Nothing,
            Some(v) if v.eq_ignore_ascii_case("Sub Main") => Startup::SubMain,
            Some(v) if kind == ProjectType::Exe => Startup::Form(v.to_string()),
            _ => Startup::SubMain,
        };
        let section = |key: &str| text.section_value("VBCompiler", key).map(str::to_string);
        ProjectSettings {
            native_code: number("CompilationType").map_or(edition.compiles_native_code(), |n| n == 0),
            optimization: match number("OptimizationType").unwrap_or(0) {
                0 => Optimization::Speed,
                2 => Optimization::Off,
                _ => Optimization::Size,
            },
            switches: NativeSwitches {
                favor_pentium_pro: flag("FavorPentiumPro(tm)"),
                code_view_debug_info: flag("CodeViewDebugInfo"),
                no_aliasing: flag("NoAliasing"),
                bounds_check: flag("BoundsCheck"),
                overflow_check: flag("OverflowCheck"),
                floating_point_check: flag("FlPointCheck"),
                fdiv_check: flag("FDIVCheck"),
                unrounded_fp: flag("UnroundedFP"),
            },
            unattended,
            retained: unattended && flag("Retained"),
            require_license_key: flag("RequireLicenseKey"),
            thread_per_object,
            max_threads,
            apartment_threaded,
            dll_base_address: text.value("DllBaseAddress").and_then(base_address).unwrap_or(DEFAULT_DLL_BASE),
            server_support_files: flag("ServerSupportFiles"),
            startup,
            version: VersionNumbers {
                major: version_part("MajorVer", 1, 1),
                minor: version_part("MinorVer", 0, 0),
                revision: version_part("RevisionVer", 0, 0),
                auto_increment: flag("AutoIncrementVer"),
            },
            version_strings: [
                string("VersionComments"),
                string("VersionCompanyName"),
                string("VersionFileDescription"),
                string("VersionLegalCopyright"),
                string("VersionLegalTrademarks"),
                string("VersionProductName"),
            ],
            title: truncated(&string("Title")),
            exe_name: string("ExeName32"),
            path: string("Path32"),
            resource_file: text.value("ResFile32").filter(|v| !v.is_empty()).map(str::to_string),
            c2_switches: section("C2Switches"),
            link_switches: section("LinkSwitches"),
        }
    }
}

/// The first [`TITLE_LENGTH`] characters.
pub fn truncated(text: &str) -> String {
    text.chars().take(TITLE_LENGTH).collect()
}

/// Leading blanks, a sign and digits; anything after them is ignored.
fn leading_number(value: &str) -> i32 {
    let value = value.trim_start_matches([' ', '\t', '\n', '\x0b', '\x0c', '\r']);
    let (negative, digits) = match value.as_bytes().first() {
        Some(b'-') => (true, &value[1..]),
        Some(b'+') => (false, &value[1..]),
        _ => (false, value),
    };
    let n = digits
        .bytes()
        .take_while(u8::is_ascii_digit)
        .fold(0i32, |n, d| n.wrapping_mul(10).wrapping_add(i32::from(d - b'0')));
    if negative {
        n.wrapping_neg()
    } else {
        n
    }
}

/// A base address, if the text is a number that is a usable one: a non-zero
/// multiple of 64K below 2G.
fn base_address(value: &str) -> Option<u32> {
    let address = integer_literal(value)?;
    (address & 0xffff == 0 && address > 0xffff && address < 0x7fff_0001).then_some(address)
}

/// A decimal, `&H` or `&O` number. Blanks may lead and trail, and one `&` may
/// follow a digit.
fn integer_literal(value: &str) -> Option<u32> {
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
            let digit = c.to_digit(radix)?;
            total = total.checked_mul(radix)?.checked_add(digit).filter(|&t| t <= limit)?;
            has_digit = true;
        } else if BLANKS.contains(&c) {
            ended |= has_digit;
        } else if c == '&' && !suffixed && !ended && has_digit {
            suffixed = true;
        } else {
            return None;
        }
    }
    Some(if negative { total.wrapping_neg() } else { total })
}

const BLANKS: [char; 2] = [' ', '\t'];
