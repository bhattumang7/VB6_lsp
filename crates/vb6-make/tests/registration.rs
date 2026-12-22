use encoding_rs::{SHIFT_JIS, WINDOWS_1252};
use vb6_formats::vbp::ProjectType;
use vb6_make::program::{registration_data, Registration, TypeLibrary};

const ID: [u8; 16] = [
    0x10, 0x11, 0x12, 0x13, 0x14, 0x15, 0x16, 0x17, 0x18, 0x19, 0x1a, 0x1b, 0x1c, 0x1d, 0x1e, 0x1f,
];

fn input<'a>() -> Registration<'a> {
    Registration {
        kind: ProjectType::Exe,
        project_name: b"Project1",
        description: None,
        help_file: None,
        library: TypeLibrary {
            id: ID,
            major: 0,
            minor: 0,
            flags: 0,
        },
        code_page: WINDOWS_1252,
    }
}

/// The record with the given string offsets and library words.
fn record(name: u32, directory: u32, description: u32, words: [u16; 3]) -> Vec<u8> {
    let mut data = Vec::new();
    for value in [0, name, directory, description] {
        data.extend_from_slice(&value.to_le_bytes());
    }
    data.extend_from_slice(&ID);
    data.extend_from_slice(&0u32.to_le_bytes());
    for word in words {
        data.extend_from_slice(&word.to_le_bytes());
    }
    // Two unused bytes, then padding up to the first string.
    data.extend_from_slice(&[0; 6]);
    data
}

#[test]
fn without_description_or_help_file() {
    let mut expected = record(0x30, 0x40, 0, [0, 0, 0]);
    expected.extend_from_slice(b"Project1\0\0\0\0\0\0\0\0\0");
    assert_eq!(registration_data(&input()), expected);
}

#[test]
fn with_description_help_file_and_library_words() {
    let registration = Registration {
        description: Some(b"An example"),
        help_file: Some(b"C:\\Help\\app.chm"),
        library: TypeLibrary {
            id: ID,
            major: 0x0102,
            minor: 0x0304,
            flags: 0x0506,
        },
        ..input()
    };
    let mut expected = record(0x30, 0x50, 0x40, [0x0506, 0x0102, 0x0304]);
    expected.extend_from_slice(b"Project1\0\0\0\0\0\0\0\0");
    expected.extend_from_slice(b"An example\0\0\0\0\0\0");
    expected.extend_from_slice(b"C:\\Help\0");
    assert_eq!(registration_data(&registration), expected);
}

#[test]
fn an_empty_description_is_a_string_of_its_own() {
    let registration = Registration {
        description: Some(b""),
        ..input()
    };
    let mut expected = record(0x30, 0x48, 0x40, [0, 0, 0]);
    expected.extend_from_slice(b"Project1\0\0\0\0\0\0\0\0");
    expected.extend_from_slice(&[0; 9]);
    assert_eq!(registration_data(&registration), expected);
}

#[test]
fn a_control_project_without_a_description_uses_its_name() {
    for description in [None, Some(&b""[..])] {
        let registration = Registration {
            kind: ProjectType::Control,
            description,
            ..input()
        };
        let mut expected = record(0x30, 0x50, 0x40, [0, 0, 0]);
        expected.extend_from_slice(b"Project1\0\0\0\0\0\0\0\0");
        expected.extend_from_slice(b"Project1\0\0\0\0\0\0\0\0");
        expected.push(0);
        assert_eq!(registration_data(&registration), expected);
    }
    let registration = Registration {
        kind: ProjectType::Control,
        description: Some(b"Own"),
        ..input()
    };
    assert_eq!(&registration_data(&registration)[0x40..0x44], b"Own\0");
}

#[test]
fn the_name_is_cut_after_41_bytes() {
    let name = [b'n'; 50];
    let registration = Registration {
        project_name: &name,
        ..input()
    };
    let mut expected = record(0x30, 0x60, 0, [0, 0, 0]);
    expected.extend_from_slice(&name[..41]);
    expected.extend_from_slice(&[0; 8]);
    assert_eq!(registration_data(&registration), expected);
}

#[test]
#[should_panic(expected = "two byte character")]
fn cutting_the_name_through_a_two_byte_character() {
    let mut name = vec![b'n'; 40];
    name.extend_from_slice(&[0x82, 0xa0]);
    registration_data(&Registration {
        project_name: &name,
        code_page: SHIFT_JIS,
        ..input()
    });
}

fn directory(help_file: &[u8], code_page: &'static encoding_rs::Encoding) -> Vec<u8> {
    let data = registration_data(&Registration {
        help_file: Some(help_file),
        code_page,
        ..input()
    });
    let at = u32::from_le_bytes(data[8..12].try_into().unwrap()) as usize;
    assert_eq!(data.last(), Some(&0));
    data[at..data.len() - 1].to_vec()
}

#[test]
fn the_directory_of_the_help_file() {
    let cases: [(&str, &str); 18] = [
        ("", ""),
        ("app.chm", ""),
        ("docs\\app.chm", "docs"),
        ("docs\\", "docs"),
        ("docs/app.chm", "docs/"),
        ("a\\\\app.chm", "a\\"),
        ("\\app.chm", "\\"),
        ("\\a\\app.chm", "\\a"),
        ("C:", "C:"),
        ("C:app.chm", "C:"),
        ("C:\\app.chm", "C:\\"),
        ("C:/app.chm", "C:/"),
        ("C:\\a\\app.chm", "C:\\a"),
        ("\\\\host", "\\\\host"),
        ("\\\\host\\share", "\\\\host\\share"),
        ("\\\\host\\share\\app.chm", "\\\\host\\share\\"),
        ("\\\\host\\share\\a\\app.chm", "\\\\host\\share\\a"),
        ("\\\\\\app.chm", "\\\\\\app.chm"),
    ];
    for (help_file, expected) in cases {
        assert_eq!(
            directory(help_file.as_bytes(), WINDOWS_1252),
            expected.as_bytes(),
            "{help_file}"
        );
    }
}

#[test]
fn a_second_byte_is_not_a_separator() {
    let path = [b'a', b'\\', 0x95, b'\\', b'x'];
    assert_eq!(directory(&path, SHIFT_JIS), b"a");
    assert_eq!(directory(&path, WINDOWS_1252), [b'a', b'\\', 0x95]);
}

#[test]
fn a_long_help_file_is_cut_before_its_directory_is_taken() {
    let mut path = b"d\\".to_vec();
    path.extend_from_slice(&[b'f'; 257]);
    path.extend_from_slice(b"\\x");
    assert_eq!(directory(&path, WINDOWS_1252), b"d");
}
