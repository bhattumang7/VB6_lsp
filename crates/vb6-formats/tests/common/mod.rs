//! Shared by the tests that run over the third-party VB6 corpus.

#![allow(dead_code)]

use std::path::{Path, PathBuf};

/// The corpus directory: `VB6_CORPUS_DIR`, else the `corpus` folder found beside
/// the repository or one level below a folder beside it.
pub fn corpus_dir() -> PathBuf {
    if let Some(dir) = std::env::var_os("VB6_CORPUS_DIR") {
        return dir.into();
    }
    let beside = Path::new(env!("CARGO_MANIFEST_DIR")).join("..").join("..").join("..");
    let direct = beside.join("corpus");
    if direct.is_dir() {
        return direct;
    }
    std::fs::read_dir(&beside)
        .into_iter()
        .flatten()
        .flatten()
        .map(|e| e.path().join("corpus"))
        .find(|p| p.is_dir())
        .unwrap_or(direct)
}

/// Every `.frm` and `.ctl` file under `dir`, recursively.
pub fn collect_forms(dir: &Path, out: &mut Vec<PathBuf>) {
    if let Ok(entries) = std::fs::read_dir(dir) {
        for e in entries.flatten() {
            let p = e.path();
            if p.is_dir() {
                collect_forms(&p, out);
            } else if let Some(ext) = p.extension() {
                let ext = ext.to_string_lossy().to_ascii_lowercase();
                if ext == "frm" || ext == "ctl" {
                    out.push(p);
                }
            }
        }
    }
}
