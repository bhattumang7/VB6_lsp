//! The data a program carries for registering its type library.

use encoding_rs::{Encoding, BIG5, EUC_KR, GBK, SHIFT_JIS};
use vb6_formats::vbp::ProjectType;

const RECORD_LEN: usize = 0x2c;
/// Every string starts on this boundary.
const ALIGNMENT: usize = 8;
/// The most bytes of the project name that are kept.
const NAME_LIMIT: usize = 41;
/// The most bytes of a help file path.
const HELP_FILE_LIMIT: usize = 259;

/// The attributes of a project's type library.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct TypeLibrary {
    pub id: [u8; 16],
    pub major: u16,
    pub minor: u16,
    pub flags: u16,
}

/// What the registration data of a project without public classes records.
/// Text is in the project's code page.
#[derive(Debug, Clone, Copy)]
pub struct Registration<'a> {
    pub kind: ProjectType,
    pub project_name: &'a [u8],
    /// The documentation string of the type library, when it has one.
    pub description: Option<&'a [u8]>,
    /// The help file as the project file states it.
    pub help_file: Option<&'a [u8]>,
    pub library: TypeLibrary,
    pub code_page: &'static Encoding,
}

/// The record, followed by the project name, the description and the directory
/// of the help file. The record holds their offsets; 0 marks an absent one.
pub fn registration_data(input: &Registration) -> Vec<u8> {
    let mut data = vec![0; RECORD_LEN];
    let name = cut(input.project_name, NAME_LIMIT, input.code_page);
    put_string(&mut data, 0x04, name);

    // A control project without a description is described by its name.
    let description = match input.description {
        None | Some([]) if input.kind == ProjectType::Control => Some(input.project_name),
        description => description,
    };
    if let Some(description) = description {
        put_string(&mut data, 0x0c, description);
    }

    let help_file = cut(
        input.help_file.unwrap_or_default(),
        HELP_FILE_LIMIT,
        input.code_page,
    );
    put_string(&mut data, 0x08, directory_of(help_file, input.code_page));

    let library = input.library;
    data[0x10..0x20].copy_from_slice(&library.id);
    for (at, value) in [
        (0x24, library.flags),
        (0x26, library.major),
        (0x28, library.minor),
    ] {
        data[at..at + 2].copy_from_slice(&value.to_le_bytes());
    }
    data
}

/// Appends a terminated string and records where it starts.
fn put_string(data: &mut Vec<u8>, field: usize, text: &[u8]) {
    data.resize(data.len().next_multiple_of(ALIGNMENT), 0);
    let at = data.len() as u32;
    data[field..field + 4].copy_from_slice(&at.to_le_bytes());
    data.extend_from_slice(text);
    data.push(0);
}

/// The bytes the character at the start of `text` takes.
fn char_len(text: &[u8], code_page: &'static Encoding) -> usize {
    let Some(&first) = text.first() else {
        return 0;
    };
    let lead = if code_page == SHIFT_JIS {
        matches!(first, 0x81..=0x9f | 0xe0..=0xfc)
    } else if code_page == GBK || code_page == EUC_KR || code_page == BIG5 {
        matches!(first, 0x81..=0xfe)
    } else {
        false
    };
    if lead && text.len() > 1 {
        2
    } else {
        1
    }
}

/// The help file path as the program header holds it.
pub fn header_help_file<'a>(path: &'a [u8], code_page: &'static Encoding) -> &'a [u8] {
    cut(path, HELP_FILE_LIMIT, code_page)
}

fn cut<'a>(text: &'a [u8], limit: usize, code_page: &'static Encoding) -> &'a [u8] {
    if text.len() <= limit {
        return text;
    }
    let mut at = 0;
    while at < limit {
        at += char_len(&text[at..], code_page);
    }
    if at != limit {
        unimplemented!("cutting text to {limit} bytes through a two byte character");
    }
    &text[..limit]
}

/// The path without its last component. The separator stays only where the
/// directory is a root.
fn directory_of<'a>(path: &'a [u8], code_page: &'static Encoding) -> &'a [u8] {
    let next = |at: usize| at + char_len(&path[at..], code_page);

    // Where the part after the drive or the server and share starts.
    let mut root = 0;
    if !path.is_empty() && path.get(next(0)) == Some(&b':') {
        root = next(next(0));
    } else if path.starts_with(b"\\\\") {
        root = 1;
        for _ in 0..2 {
            root = next(root);
            while path.get(root).is_some_and(|&byte| byte != b'\\') {
                root = next(root);
            }
        }
    }

    let mut name = root;
    let mut at = root;
    while at < path.len() {
        let after = next(at);
        if matches!(path[at], b'/' | b'\\') {
            name = after;
        }
        at = after;
    }

    let directory = &path[..name];
    match directory {
        [head @ .., b'\\'] if name - root != 1 => head,
        _ => directory,
    }
}
