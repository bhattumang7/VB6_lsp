use crate::Ansi;

/// Longest directory plus base name, with room for a number and `.OBJ`.
const PATH_LIMIT: usize = 0x104;
const NUMBER_AND_EXTENSION: usize = 8;
const ATTEMPTS: u32 = 1000;

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum ObjectNameError {
    /// The source path names no file.
    NoFileName,
    TooLong,
    /// Every numbered name is taken.
    Exhausted,
}

/// A full path cut after its last separator.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct FullPath {
    /// Everything up to and including the last separator.
    pub directory: Ansi,
    /// Empty when the path ends in a separator.
    pub file: Ansi,
}

/// Chooses an unused object file name in `output_dir` (which ends in `\`) for
/// the source whose full path ends in the file name `file`.
pub fn object_file_name(
    file: &[u8],
    output_dir: &[u8],
    mut exists: impl FnMut(&[u8]) -> bool,
) -> Result<Ansi, ObjectNameError> {
    if file.is_empty() {
        return Err(ObjectNameError::NoFileName);
    }
    let stem = match file.iter().rposition(|&b| b == b'.') {
        Some(dot) => &file[..dot],
        None => file,
    };
    if stem.len() + output_dir.len() + NUMBER_AND_EXTENSION > PATH_LIMIT {
        return Err(ObjectNameError::TooLong);
    }
    let base = [output_dir, stem].concat();
    for number in 0..ATTEMPTS {
        let mut candidate = base.clone();
        if number > 0 {
            candidate.extend_from_slice(number.to_string().as_bytes());
        }
        candidate.extend_from_slice(b".OBJ");
        if !exists(&candidate) {
            return Ok(candidate);
        }
    }
    Err(ObjectNameError::Exhausted)
}
