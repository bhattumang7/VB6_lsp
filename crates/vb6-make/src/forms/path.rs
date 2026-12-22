//! The full path a companion file name stands for.

use super::{codepage, FormError};

/// The most bytes a full path holds.
const LONGEST_FULL_PATH: usize = 259;

/// The full path of the companion file `name` of a form in the folder `directory`.
///
/// A name with a drive or a `\\server` of its own stands alone; any other one, with
/// or without folders, is looked up below the form's folder. `None` when no full path
/// comes of it.
pub(super) fn full_path(
    name: &str,
    directory: &str,
    drive_directories: &[String],
    code_page: u16,
) -> Result<Option<String>, FormError> {
    let own_drive = name.chars().nth(1) == Some(':') || name.starts_with("\\\\");
    let joined = if own_drive {
        name.to_string()
    } else {
        let separator = if directory.is_empty() || directory.ends_with('\\') {
            ""
        } else {
            "\\"
        };
        format!("{directory}{separator}{name}")
    };
    let Some(full) = resolved(&joined, drive_directories) else {
        return Ok(None);
    };
    let length = codepage::narrow(&full, code_page)?.len();
    Ok((length <= LONGEST_FULL_PATH).then_some(full))
}

fn is_separator(c: char) -> bool {
    c == '\\' || c == '/'
}

/// Write out `path` from its root: `.` and `..` are followed, `/` is `\`, and one
/// separator stands between two names. Two in a row after the root, and `..` above
/// the root, give nothing.
fn resolved(path: &str, drive_directories: &[String]) -> Option<String> {
    let mut chars = path.chars();
    let (first, second) = (chars.next()?, chars.next()?);
    let (root, mut folders, rest) = if is_separator(first) && is_separator(second) {
        let (root, rest) = share(path)?;
        (root, Vec::new(), rest)
    } else {
        if !first.is_ascii_alphabetic() || second != ':' {
            return None;
        }
        let root = format!("{first}:");
        let rest = &path[2..];
        match rest.strip_prefix(is_separator) {
            Some(rest) => (root, Vec::new(), rest),
            // Relative to where that drive currently is.
            None => {
                let current = drive_directories.iter().find(|d| {
                    d.starts_with(|c: char| c.eq_ignore_ascii_case(&first))
                })?;
                let folders = current.get(2..)?.split('\\').filter(|f| !f.is_empty()).collect();
                (root, folders, rest)
            }
        }
    };
    let mut rest = rest;
    while !rest.is_empty() {
        let end = rest.find(is_separator).unwrap_or(rest.len());
        match &rest[..end] {
            "" => return None,
            "." => {}
            ".." => {
                folders.pop()?;
            }
            folder => folders.push(folder),
        }
        rest = rest.get(end + 1..).unwrap_or_default();
    }
    if folders.is_empty() && !root.ends_with(':') {
        return Some(root);
    }
    Some(format!("{root}\\{}", folders.join("\\")))
}

/// The `\\server\share` a path starts with, and what follows it.
fn share(path: &str) -> Option<(String, &str)> {
    let mut root = String::from("\\\\");
    let mut separators = 2;
    let mut rest = &path[2..];
    if rest.is_empty() {
        return None;
    }
    while let Some(c) = rest.chars().next() {
        rest = &rest[c.len_utf8()..];
        if !is_separator(c) {
            root.push(c);
            continue;
        }
        separators += 1;
        if root.ends_with('\\') {
            return None;
        }
        if separators == 4 {
            return Some((root, rest));
        }
        root.push('\\');
    }
    if root.ends_with('\\') {
        root.pop();
    }
    Some((root, rest))
}

#[cfg(test)]
#[path = "tests/path.rs"]
mod tests;
