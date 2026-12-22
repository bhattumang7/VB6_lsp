//! What a build takes from the machine.
#![cfg(windows)]

mod build_support;
mod command_support;

use std::path::{Path, PathBuf};

use build_support::{icon, Folder};
use command_support::*;
use encoding_rs::WINDOWS_1252;
use vb6_make::build::{bind_program, BuildError, ImportSearch};
use vb6_make::settings::Edition;
use vb6_make::system::*;

#[test]
fn the_program_name_is_left_out_of_the_arguments() {
    let cases: [(&[u8], &[u8]); 7] = [
        (b"vb6 /make a.vbp", b"/make a.vbp"),
        (b"\"C:\\a b\\vb6.exe\"  /make \"a b.vbp\"", b"/make \"a b.vbp\""),
        (b"\"vb6\"/make", b"/make"),
        (b"vb6\t\t/m", b"/m"),
        (b"vb6", b""),
        (b"\"vb6", b""),
        (b"", b""),
    ];
    for (line, arguments) in cases {
        assert_eq!(arguments_of(line), arguments, "{line:?}");
    }
}

#[test]
fn the_edition_is_named_or_refused() {
    assert_eq!(edition_named(Some("Learning")), Ok(Edition::Learning));
    assert_eq!(edition_named(Some("professional")), Ok(Edition::Professional));
    assert_eq!(edition_named(Some("ENTERPRISE")), Ok(Edition::Enterprise));
    assert_eq!(edition_named(Some("")), Err(SystemError::UnknownEdition(String::new())));
    assert_eq!(edition_named(None), Err(SystemError::EditionNotNamed));
}

#[test]
fn numbers_stop_at_the_first_other_character() {
    assert_eq!(hexadecimal(b"409"), 0x409);
    assert_eq!(hexadecimal(b"  0x40Cz1"), 0x40C);
    assert_eq!(hexadecimal(b"-1"), u32::MAX);
    assert_eq!(hexadecimal(b"+a"), 10);
    assert_eq!(hexadecimal(b""), 0);
    assert_eq!(decimal(b" 1033 "), 1033);
    assert_eq!(decimal(b"-2x"), u32::MAX - 1);
    assert_eq!(decimal(b"+7"), 7);
    assert_eq!(decimal(b"x"), 0);
}

#[test]
fn the_native_system_directory_stands_for_the_32_bit_one() {
    let native = Path::new("C:\\Windows\\system32");
    let libraries = Path::new("C:\\Windows\\SysWOW64");
    let seen = |directory: &str| as_32_bit(Path::new(directory), native, libraries);
    assert_eq!(seen("c:\\windows\\System32"), libraries);
    assert_eq!(seen("C:\\Windows\\System32\\"), libraries);
    assert_eq!(seen("C:\\Windows\\system32\\wbem"), libraries.join("wbem"));
    assert_eq!(seen("C:\\Windows"), PathBuf::from("C:\\Windows"));
    assert_eq!(seen("C:\\Windows\\system32x"), PathBuf::from("C:\\Windows\\system32x"));
}

#[test]
fn an_installation_gives_its_icon_and_languages() {
    let folder = Folder::new("system_installation");
    let product = resources(&[(0x100, 1, icon())]);
    let write = |name: &str, section: &[u8]| {
        let file = library(0x40_0000, 0, (2, section.len() as u32), section);
        std::fs::write(folder.path.join(name), file).unwrap();
    };
    write(PRODUCT_FILE, &product);
    write(LANGUAGE_FILE, &resources(&strings(&[(0xfc, "A.DLL"), (0xfd, "407")])));
    assert_eq!(default_icon(&folder.path), Ok(icon()));
    let (language, environment) = languages(&folder.path).unwrap();
    assert_eq!(environment, 0x400, "no string says the environment's language");
    assert_eq!(language.library, b"A.DLL");
    assert_eq!(language.id, 0x407);
    assert_eq!(language.secondary_library, b"");
    assert_eq!(language.secondary_id, 0);
    assert_eq!(language.override_id, 0x409);

    write(PRODUCT_FILE, &resources(&[(0x100, 2, icon())]));
    assert_eq!(
        default_icon(&folder.path),
        Err(SystemError::NoDefaultIcon(folder.path.join(PRODUCT_FILE)))
    );
    std::fs::remove_file(folder.path.join(PRODUCT_FILE)).unwrap();
    assert_eq!(
        default_icon(&folder.path),
        Err(SystemError::Installation(folder.path.join(PRODUCT_FILE)))
    );
}

#[test]
fn a_library_is_taken_from_the_current_directory_then_the_others_in_order() {
    let folder = Folder::new("system_search");
    let [current, first, second] = ["current", "first", "second"].map(|name| folder.path.join(name));
    for directory in [&current, &first, &second] {
        std::fs::create_dir_all(directory).unwrap();
    }
    for path in [
        current.join("a.dll"),
        first.join("a.dll"),
        first.join("b.dll"),
        second.join("b.dll"),
        second.join("c.dll"),
        first.join("d.exe"),
        current.join("e"),
    ] {
        std::fs::write(path, b"x").unwrap();
    }
    let search = ImportSearch {
        current: current.clone(),
        directories: vec![first.clone(), second.clone()],
        code_page: WINDOWS_1252,
    };
    assert_eq!(search.find("a.dll"), Some(current.join("a.dll")));
    assert_eq!(search.find("b.dll"), Some(first.join("b.dll")));
    assert_eq!(search.find("c.dll"), Some(second.join("c.dll")));
    assert_eq!(search.find("d"), Some(first.join("d.exe")));
    assert_eq!(search.find("d."), None);
    assert_eq!(search.find("e"), Some(current.join("e")));
    assert_eq!(search.find("f.dll"), None);
}

#[test]
fn a_file_with_nothing_to_bind_keeps_its_bytes() {
    let folder = Folder::new("system_unbound");
    let search = ImportSearch {
        current: folder.path.clone(),
        directories: Vec::new(),
        code_page: WINDOWS_1252,
    };
    let path = folder.path.join("a.exe");
    std::fs::write(&path, b"not a program").unwrap();
    bind_program(&path, &search).unwrap();
    assert_eq!(std::fs::read(&path).unwrap(), b"not a program");

    let missing = folder.path.join("b.exe");
    assert!(matches!(
        bind_program(&missing, &search),
        Err(BuildError::Write { path, .. }) if path == missing
    ));
}
