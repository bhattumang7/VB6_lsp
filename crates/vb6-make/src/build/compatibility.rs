//! The compatible component a project names, looked at while the project loads.

use std::fs::OpenOptions;
use std::path::{Path, PathBuf};

use vb6_formats::vbp::{CompatibilityMode, CompatibilitySettings, ProjectType};

use super::{BuildError, Unsupported};
use crate::options::Rejection;

/// Whether the file can be opened for reading while no one else writes it.
fn opens(path: &Path) -> bool {
    let mut options = OpenOptions::new();
    options.read(true);
    #[cfg(windows)]
    std::os::windows::fs::OpenOptionsExt::share_mode(&mut options, 1);
    options.open(path).is_ok()
}

/// The component a DLL is to stay compatible with.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Compatible {
    /// Project or binary compatibility.
    pub mode: CompatibilityMode,
    pub path: PathBuf,
}

/// A compatibility mode needs the file it names, and binary compatibility needs
/// one to be named. Only an ActiveX DLL is made to stay compatible with it.
pub(super) fn check(
    settings: &CompatibilitySettings,
    directory: &Path,
    kind: ProjectType,
) -> Result<Option<Compatible>, BuildError> {
    if settings.mode == CompatibilityMode::NoCompatibility {
        return Ok(None);
    }
    let named = settings.compatible_exe_setting.as_deref().filter(|path| !path.is_empty());
    let refused = |path: String| Err(BuildError::Rejected(Rejection::CompatibleComponent(path)));
    let Some(named) = named else {
        return match settings.mode {
            CompatibilityMode::Binary => refused(String::new()),
            _ => Ok(None),
        };
    };
    let joined = directory.join(named);
    let path = std::path::absolute(&joined).unwrap_or(joined);
    let name = path.to_string_lossy().into_owned();
    if !opens(&path) {
        return refused(name);
    }
    if kind != ProjectType::OleDll {
        return Err(BuildError::Unsupported { part: Unsupported::CompatibleComponent, name });
    }
    Ok(Some(Compatible { mode: settings.mode, path }))
}
