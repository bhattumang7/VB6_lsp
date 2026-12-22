//! The compatible component a project names, looked at while the project loads.

use std::fs::OpenOptions;
use std::path::Path;

use vb6_formats::vbp::{CompatibilityMode, CompatibilitySettings};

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

/// A compatibility mode needs the file it names, and binary compatibility needs
/// one to be named. Reading the component in that file is not supported.
pub(super) fn check(settings: &CompatibilitySettings, directory: &Path) -> Result<(), BuildError> {
    if settings.mode == CompatibilityMode::NoCompatibility {
        return Ok(());
    }
    let named = settings.compatible_exe_setting.as_deref().filter(|path| !path.is_empty());
    let refused = |path: String| Err(BuildError::Rejected(Rejection::CompatibleComponent(path)));
    let Some(named) = named else {
        return match settings.mode {
            CompatibilityMode::Binary => refused(String::new()),
            _ => Ok(()),
        };
    };
    let joined = directory.join(named);
    let path = std::path::absolute(&joined).unwrap_or(joined);
    let name = path.to_string_lossy().into_owned();
    if opens(&path) {
        Err(BuildError::Unsupported { part: Unsupported::CompatibleComponent, name })
    } else {
        refused(name)
    }
}
