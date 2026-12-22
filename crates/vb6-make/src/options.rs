//! The options a build is run with, and the conditions that reject a build.

use std::fs::OpenOptions;
use std::io;
use std::path::{Path, PathBuf};

use encoding_rs::Encoding;
use vb6_formats::vbp::{ProjectType, VbpFile};

use crate::settings::{
    extension, is_in_process, truncated, Edition, Optimization, ProjectSettings, Startup,
};

/// Bits of [`BuildOptions::flags`].
pub mod flags {
    pub const NATIVE_CODE: u32 = 0x1;
    pub const IN_PROCESS: u32 = 0x2;
    pub const CODE_VIEW_DEBUG_INFO: u32 = 0x4;
    pub const OPTIMIZE: u32 = 0x80;
    pub const NO_ALIASING: u32 = 0x100;
    pub const OPTIMIZE_SPEED: u32 = 0x200;
    pub const NO_OVERFLOW_CHECK: u32 = 0x400;
    pub const NO_FLOATING_POINT_CHECK: u32 = 0x800;
    pub const NO_BOUNDS_CHECK: u32 = 0x1000;
    pub const FAVOR_PENTIUM_PRO: u32 = 0x2000;
    pub const NO_FDIV_CHECK: u32 = 0x4000;
    pub const MULTITHREADED: u32 = 0x8000;
    pub const UNROUNDED_FP: u32 = 0x1_0000;
}

/// The library compiled programs run on.
pub const RUNTIME_LIBRARY: &str = "MSVBVM60.DLL";
/// The library native code is linked with, in the installation directory.
pub const NATIVE_LIBRARY: &str = "VBAEXE6.LIB";
/// Where a program that is not a library is loaded.
pub const PROGRAM_BASE_ADDRESS: u32 = 0x40_0000;

/// What surrounds the project: the installation and the command line.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BuildEnvironment {
    pub edition: Edition,
    /// The directory VB6 is installed in.
    pub product_directory: PathBuf,
    /// The output file named on the command line.
    pub requested_output: Option<String>,
    /// The output directory named on the command line.
    pub output_directory: Option<PathBuf>,
}

/// What compiling the project's sources tells about it.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct SourceFacts {
    /// A standard module has a `Sub Main` without parameters.
    pub has_sub_main: bool,
    /// The startup setting names a form of the project.
    pub startup_form_exists: bool,
    /// Some component can be created from outside: it is public, a library's
    /// is also creatable there, and it is not a property page.
    pub has_creatable_component: bool,
    /// Some module is a public object.
    pub has_public_object: bool,
    /// Some designer of the project shows a user interface.
    pub has_visual_designer: bool,
}

/// Why a project is not built.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Rejection {
    /// No licensed edition; nothing is reported.
    Unlicensed,
    UnattendedWithUserInterface,
    /// Retention needs an unattended, in-process project.
    RetainedNotAllowed,
    NoCreatableComponent,
    NoPublicUserControl,
    /// A program has neither a startup form nor `Sub Main`.
    MissingStartup,
    /// A component project starts with `Sub Main` but has none.
    MissingSubMain,
    /// The output file exists and cannot be written.
    OutputInUse(PathBuf),
    /// The output has the extension of a file the build itself writes beside it.
    OutputNameTaken(PathBuf),
    /// The component a compatibility mode needs is not named or cannot be
    /// opened; the full path named, or nothing.
    CompatibleComponent(String),
}

impl Rejection {
    /// The identifier of the message shown, if one is.
    pub fn message_id(&self) -> Option<u32> {
        Some(match self {
            Rejection::Unlicensed => return None,
            Rejection::UnattendedWithUserInterface => 23244,
            Rejection::RetainedNotAllowed => 23247,
            Rejection::NoCreatableComponent => 23243,
            Rejection::NoPublicUserControl => 23305,
            Rejection::MissingStartup => 23050,
            Rejection::MissingSubMain => 23222,
            Rejection::OutputInUse(_) => 23029,
            Rejection::OutputNameTaken(_) => 23017,
            Rejection::CompatibleComponent(_) => 23264,
        })
    }
}

/// Everything the compiler and linker are told about a build.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BuildOptions {
    /// A combination of [`flags`].
    pub flags: u32,
    pub image_version: (u16, u16),
    pub subsystem_version: (u16, u16),
    pub base_address: u32,
    pub runtime_library: &'static str,
    pub output: PathBuf,
    pub product_directory: PathBuf,
    pub c2_switches: Option<String>,
    pub link_switches: Option<String>,
    /// Written beside the program for server support.
    pub type_library: Option<PathBuf>,
    /// Linked into native code.
    pub native_library: Option<PathBuf>,
}

/// The build options of a project, or the first reason to reject the build.
///
/// `project_path` is the full path of the project file.
pub fn build_options(
    project: &VbpFile,
    project_path: &Path,
    settings: &ProjectSettings,
    facts: &SourceFacts,
    environment: &BuildEnvironment,
) -> io::Result<Result<BuildOptions, Rejection>> {
    let kind = project.project_type;
    if let Err(rejection) = check_project(project, settings, facts, environment) {
        return Ok(Err(rejection));
    }
    let output = output_path(kind, project_path, settings, environment)?;
    if let Err(rejection) = check_output_writable(&output).and_then(|()| check_startup(kind, settings, facts)) {
        return Ok(Err(rejection));
    }

    let mut type_library = None;
    if settings.server_support_files && facts.has_public_object {
        let taken = output
            .extension()
            .is_some_and(|e| e.eq_ignore_ascii_case("TLB") || e.eq_ignore_ascii_case("VBR"));
        if taken {
            return Ok(Err(Rejection::OutputNameTaken(output)));
        }
        type_library = Some(output.with_extension("TLB"));
    }

    let native = settings.native_code && environment.edition.compiles_native_code();
    Ok(Ok(BuildOptions {
        flags: option_flags(kind, settings, native),
        // Version numbers are at most 9999.
        image_version: (settings.version.major as u16, settings.version.minor as u16),
        subsystem_version: (4, 0),
        base_address: if is_in_process(kind) { settings.dll_base_address } else { PROGRAM_BASE_ADDRESS },
        runtime_library: RUNTIME_LIBRARY,
        output,
        product_directory: environment.product_directory.clone(),
        c2_switches: settings.c2_switches.clone(),
        link_switches: settings.link_switches.clone(),
        type_library,
        native_library: native.then(|| environment.product_directory.join(NATIVE_LIBRARY)),
    }))
}

fn check_project(
    project: &VbpFile,
    settings: &ProjectSettings,
    facts: &SourceFacts,
    environment: &BuildEnvironment,
) -> Result<(), Rejection> {
    let kind = project.project_type;
    if environment.edition == Edition::Unlicensed {
        return Err(Rejection::Unlicensed);
    }
    let shows_interface = !project.forms.is_empty()
        || !project.user_controls.is_empty()
        || !project.property_pages.is_empty()
        || !project.user_documents.is_empty()
        || facts.has_visual_designer;
    if settings.unattended && shows_interface {
        return Err(Rejection::UnattendedWithUserInterface);
    }
    if settings.retained && !(settings.unattended && is_in_process(kind)) {
        return Err(Rejection::RetainedNotAllowed);
    }
    if kind != ProjectType::Exe && !facts.has_creatable_component {
        return Err(if kind == ProjectType::Control {
            Rejection::NoPublicUserControl
        } else {
            Rejection::NoCreatableComponent
        });
    }
    Ok(())
}

fn check_startup(kind: ProjectType, settings: &ProjectSettings, facts: &SourceFacts) -> Result<(), Rejection> {
    match &settings.startup {
        Startup::Nothing => Ok(()),
        Startup::Form(_) if facts.startup_form_exists => Ok(()),
        Startup::Form(_) | Startup::SubMain if facts.has_sub_main => Ok(()),
        _ if is_in_process(kind) => Err(Rejection::MissingSubMain),
        _ => Err(Rejection::MissingStartup),
    }
}

/// An existing output file must be open to exclusive writing.
pub fn check_output_writable(output: &Path) -> Result<(), Rejection> {
    if std::fs::metadata(output).is_err() {
        return Ok(());
    }
    let mut options = OpenOptions::new();
    options.write(true);
    #[cfg(windows)]
    std::os::windows::fs::OpenOptionsExt::share_mode(&mut options, 0);
    match options.open(output) {
        Ok(_) => Ok(()),
        Err(_) => Err(Rejection::OutputInUse(output.to_path_buf())),
    }
}

fn option_flags(kind: ProjectType, settings: &ProjectSettings, native: bool) -> u32 {
    let mut value = 0;
    let mut set = |on: bool, bit: u32| {
        if on {
            value |= bit;
        }
    };
    set(is_in_process(kind), flags::IN_PROCESS);
    if native {
        let s = &settings.switches;
        set(true, flags::NATIVE_CODE);
        set(settings.optimization != Optimization::Off, flags::OPTIMIZE);
        set(settings.optimization == Optimization::Speed, flags::OPTIMIZE_SPEED);
        set(s.favor_pentium_pro, flags::FAVOR_PENTIUM_PRO);
        set(s.code_view_debug_info, flags::CODE_VIEW_DEBUG_INFO);
        set(s.no_aliasing, flags::NO_ALIASING);
        set(s.bounds_check, flags::NO_BOUNDS_CHECK);
        set(s.overflow_check, flags::NO_OVERFLOW_CHECK);
        set(s.floating_point_check, flags::NO_FLOATING_POINT_CHECK);
        set(s.fdiv_check, flags::NO_FDIV_CHECK);
        set(s.unrounded_fp, flags::UNROUNDED_FP);
    }
    set(is_multithreaded(kind, settings), flags::MULTITHREADED);
    value
}

/// Whether the program's components can run on more than one thread.
pub fn is_multithreaded(kind: ProjectType, settings: &ProjectSettings) -> bool {
    match kind {
        ProjectType::Exe => false,
        ProjectType::OleExe => settings.max_threads >= 2 || settings.thread_per_object,
        ProjectType::OleDll | ProjectType::Control => settings.apartment_threaded,
    }
}

/// A file name with the project type's extension added unless it already ends in it.
pub fn output_file_name(name: &str, kind: ProjectType) -> String {
    let wanted = extension(kind);
    let has_it = name
        .rfind('.')
        .filter(|&dot| dot > 0)
        .is_some_and(|dot| name[dot + 1..].eq_ignore_ascii_case(wanted));
    if has_it {
        name.to_string()
    } else if name.ends_with('.') {
        format!("{name}{wanted}")
    } else {
        format!("{name}.{wanted}")
    }
}

/// The full path of the program a build writes.
pub fn output_path(
    kind: ProjectType,
    project_path: &Path,
    settings: &ProjectSettings,
    environment: &BuildEnvironment,
) -> io::Result<PathBuf> {
    let project_directory = project_path.parent().unwrap_or(Path::new(""));
    let output = if let Some(name) = &environment.requested_output {
        // Relative to the current directory.
        std::path::absolute(output_file_name(name, kind))?
    } else if settings.exe_name.is_empty() {
        project_path.with_extension(extension(kind))
    } else if settings.path.is_empty() {
        std::path::absolute(project_directory.join(&settings.exe_name))?
    } else {
        let name = Path::new(&settings.exe_name).file_name().unwrap_or_default();
        std::path::absolute(join_on_drive(project_directory, &settings.path).join(name))?
    };
    Ok(match (&environment.output_directory, output.file_name()) {
        (Some(directory), Some(name)) => std::path::absolute(directory.join(name))?,
        _ => output,
    })
}

/// Joins a path to a directory; a drive-relative path on the directory's own
/// drive is relative to the directory.
fn join_on_drive(directory: &Path, path: &str) -> PathBuf {
    let bytes = path.as_bytes();
    let drive_relative = bytes.len() >= 2 && bytes[1] == b':' && !matches!(bytes.get(2), Some(b'\\' | b'/'));
    if drive_relative && directory.to_str().is_some_and(|d| d.starts_with(&path[..2])) {
        directory.join(&path[2..])
    } else {
        directory.join(path)
    }
}

/// A form of the project, as far as the choice of the program's icon goes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormEntry<'a> {
    pub name: &'a str,
    /// It is the first of the project file's references, components and files.
    pub first_entry: bool,
    /// It is a form a program can start with.
    pub can_start: bool,
}

/// Which of `forms`, in the project file's order, gives the program its icon.
/// `None` leaves the program the default icon.
///
/// A form that is the project's first entry is the icon form if a program can
/// start with it, whatever `IconForm` says; a later form that `IconForm` names
/// takes its place. Without an icon form the startup form gives the icon.
pub fn icon_form(forms: &[FormEntry], setting: Option<&str>, startup: &Startup) -> Option<usize> {
    let same = |a: &str, b: &str| a.to_lowercase() == b.to_lowercase();
    let chosen = forms.iter().rposition(|form| {
        if form.first_entry {
            form.can_start
        } else {
            setting.is_some_and(|name| same(name, form.name))
        }
    });
    chosen.or_else(|| match startup {
        Startup::Form(name) => forms.iter().position(|form| form.can_start && same(name, form.name)),
        Startup::Nothing | Startup::SubMain => None,
    })
}

/// The name the program shows as its title: the `Title` setting, or the
/// project file's name.
pub fn application_title(
    project_path: &Path,
    settings: &ProjectSettings,
    code_page: &'static Encoding,
) -> String {
    if settings.title.is_empty() {
        truncated(&project_path.file_stem().unwrap_or_default().to_string_lossy(), code_page)
    } else {
        truncated(&settings.title, code_page)
    }
}
