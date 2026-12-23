//! Why a project was not built.

use std::fmt;
use std::io;
use std::path::PathBuf;

use vb6_build::ObjectNameError;
use vb6_compile::CompileError;
use vb6_link::{BindError, LinkError};
use vb6_syntax::frontend::diagnostics::Diagnostic;

use super::type_library::PlainLibraryError;
use crate::icon::IconError;
use crate::options::Rejection;
use crate::user_resources::ResourceFileError;

/// A part of a project the build does not make yet.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Unsupported {
    Form,
    /// A `Static` procedure of a standard module.
    StaticProcedure,
    /// A class module whose header is missing or says more than that the class
    /// is for its own project.
    ClassHeader,
    /// A class module named `Main`.
    ClassNamedMain,
    UserControl,
    PropertyPage,
    UserDocument,
    Designer,
    /// An ActiveX component the project uses.
    Component,
    /// A reference to another project.
    ProjectReference,
    NativeCode,
    LinkSwitches,
    /// Saving the project file with conditional compilation constants.
    SavedConstants,
    /// Saving the project file of a project with a compatibility mode.
    SavedCompatibility,
    /// Saving the project file of a project without a name.
    SavedName,
    /// Saving a reference to a library that does not load, or whose registered
    /// path holds environment variables, or whose path cannot be resolved.
    SavedReference,
    /// Saving a debug startup that names no component.
    SavedDebugStartup,
    /// Reading the component a compatibility mode compares with.
    CompatibleComponent,
    /// A `Declare` statement named `Main` for the program to start with.
    DeclaredSubMain,
    /// A standard module in an ActiveX DLL.
    ServerStandardModule,
    /// A class of an ActiveX DLL that is not public.
    ServerPrivateClass,
    /// A public class of an ActiveX DLL that other programs cannot create.
    ServerUncreatableClass,
    /// More than one class in an ActiveX DLL.
    ServerSeveralClasses,
    /// A public class whose header does not say that it is `MultiUse`.
    ServerClassInstancing,
    /// A public class with the name of the project.
    ServerClassNamedAsProject,
    /// The type library and registration files for server support.
    ServerSupportFiles,
    /// An ActiveX DLL that requires a licence key.
    ServerLicenseKey,
    /// A resource of the project's resource file where the type library goes.
    ServerTypeLibraryResource,
    /// A `Public` variable of a class of an ActiveX DLL whose name the program would spell
    /// otherwise than the source does.
    ServerNameSpelling,
    /// A class of an ActiveX DLL whose compatible component has published
    /// earlier identifiers that the class must answer to as well.
    ServerEarlierInterfaces,
}

#[derive(Debug)]
pub enum BuildError {
    Rejected(Rejection),
    /// `name` is the module, file or reference concerned; empty for a setting.
    Unsupported { part: Unsupported, name: String },
    Read { path: PathBuf, error: io::Error },
    /// `Main` names a module, the project, a variable or a constant.
    MainNameTaken,
    /// `Main` is a property.
    InvalidUseOfProperty,
    /// The name is declared more than once.
    AmbiguousName(String),
    /// The project's own conditional compilation arguments cannot be read.
    ConditionalConstants,
    /// A module has errors.
    Source { module: String, errors: Vec<Diagnostic> },
    Resources(ResourceFileError),
    Icon(IconError),
    TypeLibrary(PlainLibraryError),
    Compile(CompileError),
    Link(LinkError),
    /// The program was written, but what binding it to its imports gives is
    /// not defined.
    Bind(BindError),
    /// No object file can be named beside the output.
    ObjectName(ObjectNameError),
    /// No new identifier could be made.
    NoIdentifier,
    /// A name with characters the project's code page does not have.
    Name(String),
    Write { path: PathBuf, error: io::Error },
}

impl BuildError {
    /// The text the command line build reports, for the failures whose text is known.
    pub fn message(&self) -> Option<String> {
        let rejection = match self {
            BuildError::Rejected(rejection) => rejection,
            BuildError::MainNameTaken => {
                return Some("Main can't be module, type, project, or form name".into())
            }
            BuildError::InvalidUseOfProperty => return Some("Invalid use of property".into()),
            BuildError::AmbiguousName(name) => return Some(format!("Ambiguous name detected: {name}")),
            _ => return None,
        };
        let with_path = |text: &str, path: &PathBuf| format!("{text}: '{}'", path.display());
        Some(match rejection {
            Rejection::Unlicensed => "No make available in the Working Model Edition".into(),
            Rejection::UnattendedWithUserInterface => {
                "Unattended Project Cannot be visible at runtime.".into()
            }
            Rejection::RetainedNotAllowed => "Retained Project cannot be unloaded.".into(),
            Rejection::NoCreatableComponent => {
                "No creatable public component detected.\nPress F1 for more information.".into()
            }
            Rejection::NoPublicUserControl => {
                "No public UserControl detected.\nPress F1 for more information.".into()
            }
            Rejection::MissingStartup => "Must have startup form or Sub Main()".into(),
            Rejection::MissingSubMain => "Sub Main() doesn't exist".into(),
            Rejection::OutputInUse(path) => with_path("Permission denied", path),
            Rejection::OutputNameTaken(path) => with_path("File already exists", path),
            Rejection::CompatibleComponent(path) => {
                format!("Unable to set the version compatible component: {path}")
            }
        })
    }
}

impl fmt::Display for BuildError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        if let Some(message) = self.message() {
            return f.write_str(&message);
        }
        match self {
            // These have a message.
            BuildError::Rejected(_)
            | BuildError::MainNameTaken
            | BuildError::InvalidUseOfProperty
            | BuildError::AmbiguousName(_) => Ok(()),
            BuildError::Unsupported { part, name } => write!(f, "not supported yet: {part:?} {name}"),
            BuildError::Read { path, error } => write!(f, "cannot read {}: {error}", path.display()),
            BuildError::ConditionalConstants => f.write_str("invalid conditional compilation arguments"),
            BuildError::Source { module, errors } => write!(f, "errors in {module}: {errors:?}"),
            BuildError::Resources(error) => write!(f, "{error:?}"),
            BuildError::Icon(error) => write!(f, "{error:?}"),
            BuildError::TypeLibrary(error) => write!(f, "cannot make the type library: {error:?}"),
            BuildError::Compile(error) => error.fmt(f),
            BuildError::Link(error) => error.fmt(f),
            BuildError::Bind(error) => error.fmt(f),
            BuildError::ObjectName(error) => write!(f, "cannot name an object file: {error:?}"),
            BuildError::NoIdentifier => f.write_str("no new identifier could be made"),
            BuildError::Name(name) => write!(f, "{name} is not in the project's code page"),
            BuildError::Write { path, error } => write!(f, "cannot write {}: {error}", path.display()),
        }
    }
}

impl std::error::Error for BuildError {}
