//! Writing the addresses of imported functions into the program that was built.

use std::fs;
use std::io;
use std::path::{Path, PathBuf};

use encoding_rs::Encoding;
use vb6_link::{bind, Bound};

use super::BuildError;

/// Where the libraries a program imports from are looked for.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ImportSearch {
    /// The directory a name is first taken relative to.
    pub current: PathBuf,
    /// The directories searched after it, in order.
    pub directories: Vec<PathBuf>,
    /// The code page of the names in an import table.
    pub code_page: &'static Encoding,
}

impl ImportSearch {
    /// The file a library name stands for: the name itself from the current
    /// directory, else the first of the directories that has it. In the
    /// directories a name without an extension is that of an `.exe`.
    pub fn find(&self, name: &str) -> Option<PathBuf> {
        let here = self.current.join(name);
        if here.is_file() {
            return Some(here);
        }
        let mut wanted = PathBuf::from(name);
        if wanted.extension().is_none() && !name.ends_with('.') {
            wanted.set_extension("exe");
        }
        self.directories
            .iter()
            .map(|directory| directory.join(&wanted))
            .find(|path| path.is_file())
    }

    fn load(&self, name: &[u8]) -> Option<Vec<u8>> {
        let (name, _) = self.code_page.decode_without_bom_handling(name);
        fs::read(self.find(&name)?).ok()
    }
}

/// Binds the program at `path`. A program there is nothing to bind in keeps
/// its bytes.
pub fn bind_program(path: &Path, search: &ImportSearch) -> Result<(), BuildError> {
    let failed = |error: io::Error| BuildError::Write { path: path.into(), error };
    let image = fs::read(path).map_err(failed)?;
    match bind(&image, &mut |name| search.load(name)).map_err(BuildError::Bind)? {
        Bound::Image(bound) => fs::write(path, bound).map_err(failed),
        Bound::Unchanged(_) => Ok(()),
    }
}
