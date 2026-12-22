//! Where the program is written, and what the project's resource file puts in it.

mod build_support;

use build_support::*;
use vb6_make::build::{build, write_log, BuildError};
use vb6_make::options::Rejection;

const PROJECT: &str = "Type=Exe\r\nModule=Module1; Module1.bas\r\nStartup=\"Sub Main\"\r\nCompilationType=-1\r\n";
const MAIN: &str = "Sub Main()\nEnd Sub\n";

fn project(test: &str, extra: &str) -> Folder {
    let folder = Folder::new(test);
    folder.write("p.vbp", &format!("{PROJECT}{extra}"));
    folder.write("Module1.bas", MAIN);
    folder
}

#[test]
fn the_output_directory_takes_the_outputs_name() {
    let folder = project("outdir", "ExeName32=\"Named.exe\"\r\n");
    std::fs::create_dir(folder.path.join("out")).unwrap();
    let mut input = folder.input("p.vbp");
    input.environment.output_directory = Some(folder.path.join("out"));
    let written = build(&input).unwrap();
    assert_eq!(written, folder.path.join("out").join("Named.exe"));
    assert!(written.exists());
    assert!(!folder.path.join("Named.exe").exists());
}

#[cfg(windows)]
#[test]
fn an_output_file_in_use_is_refused_and_logged() {
    use std::os::windows::fs::OpenOptionsExt;

    let folder = project("locked", "");
    let output = folder.path.join("p.exe");
    std::fs::write(&output, b"old").unwrap();
    let held = std::fs::OpenOptions::new().read(true).share_mode(0).open(&output).unwrap();
    let error = build(&folder.input("p.vbp")).unwrap_err();
    assert!(
        matches!(&error, BuildError::Rejected(Rejection::OutputInUse(path)) if *path == output),
        "{error:?}"
    );
    let log = folder.path.join("log.txt");
    write_log(&log, Some("p.exe"), Err(&error), encoding_rs::WINDOWS_1252).unwrap();
    let expected =
        format!("\r\nPermission denied: '{}'\r\nBuild of 'p.exe' failed.\r\n", output.display());
    assert_eq!(std::fs::read(&log).unwrap(), expected.as_bytes());
    drop(held);
    assert_eq!(std::fs::read(&output).unwrap(), b"old");
}

/// One record of a compiled resource file with a named type and name.
fn record(kind: &str, name: &str, language: u16, data: &[u8]) -> Vec<u8> {
    let mut names: Vec<u8> = [kind, name]
        .iter()
        .flat_map(|text| text.encode_utf16().chain([0]))
        .flat_map(u16::to_le_bytes)
        .collect();
    names.resize(names.len().next_multiple_of(4), 0);
    let header = 8 + names.len() + 16;
    let mut bytes = Vec::new();
    bytes.extend((data.len() as u32).to_le_bytes());
    bytes.extend((header as u32).to_le_bytes());
    bytes.extend(names);
    bytes.extend([0; 6]);
    bytes.extend(language.to_le_bytes());
    bytes.extend([0; 8]);
    bytes.extend_from_slice(data);
    bytes.resize(bytes.len().next_multiple_of(4), 0);
    bytes
}

#[derive(Debug, PartialEq, Eq)]
enum Id {
    Number(u32),
    Name(String),
}

/// Every resource of a program: type, name, language and bytes.
fn resources(program: &[u8]) -> Vec<(Id, Id, Id, Vec<u8>)> {
    let pe = dword(program, 0x3C) as usize;
    let optional = pe + 24;
    let address = dword(program, optional + 96 + 2 * 8);
    let sections = optional + usize::from(word(program, pe + 20));
    let header = (0..usize::from(word(program, pe + 6)))
        .map(|i| sections + 40 * i)
        .find(|&at| dword(program, at + 12) == address)
        .unwrap();
    let start = dword(program, header + 20) as usize;
    let root = &program[start..];

    fn entries(root: &[u8], at: usize) -> Vec<(Id, u32)> {
        let count = usize::from(word(root, at + 12) + word(root, at + 14));
        (0..count)
            .map(|i| {
                let id = dword(root, at + 16 + 8 * i);
                let id = if id & 0x8000_0000 == 0 {
                    Id::Number(id)
                } else {
                    let at = (id & 0x7FFF_FFFF) as usize;
                    let units: Vec<u16> =
                        (0..usize::from(word(root, at))).map(|i| word(root, at + 2 + 2 * i)).collect();
                    Id::Name(String::from_utf16(&units).unwrap())
                };
                (id, dword(root, at + 20 + 8 * i) & 0x7FFF_FFFF)
            })
            .collect()
    }

    let mut found = Vec::new();
    for (kind, at) in entries(root, 0) {
        for (name, at) in entries(root, at as usize) {
            for (language, at) in entries(root, at as usize) {
                let data = (dword(root, at as usize) - address) as usize;
                let length = dword(root, at as usize + 4) as usize;
                let kind = match &kind {
                    Id::Number(n) => Id::Number(*n),
                    Id::Name(n) => Id::Name(n.clone()),
                };
                let name = match &name {
                    Id::Number(n) => Id::Number(*n),
                    Id::Name(n) => Id::Name(n.clone()),
                };
                found.push((kind, name, language, root[data..data + length].to_vec()));
            }
        }
    }
    found
}

#[test]
fn a_resource_files_names_beyond_ascii_keep_their_characters() {
    let folder = project("resource_names", "ResFile32=\"r.res\"\r\n");
    let mut file = vec![0, 0, 0, 0, 0x20, 0, 0, 0, 0xFF, 0xFF, 0, 0, 0xFF, 0xFF, 0, 0];
    file.resize(0x20, 0);
    file.extend(record("\u{dc}BER", "CAF\u{c9}", 0x40C, b"abc"));
    std::fs::write(folder.path.join("r.res"), file).unwrap();
    let program = std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap();
    let named: Vec<_> = resources(&program)
        .into_iter()
        .filter(|(kind, ..)| matches!(kind, Id::Name(_)))
        .collect();
    assert_eq!(
        named,
        [(
            Id::Name("\u{dc}BER".into()),
            Id::Name("CAF\u{c9}".into()),
            Id::Number(0x40C),
            b"abc".to_vec()
        )]
    );
}
