//! ActiveX DLLs that stay compatible with an earlier build of themselves.

#[path = "build_support/mod.rs"]
mod build_support;

use std::path::PathBuf;

use build_support::*;
use vb6_make::build::{build, BuildError, BuildInput, PlainLibraryError, Unsupported};
use vb6_typelib::write::{
    CompatibilityError, CompatibleError, EarlierError, Incompatibility, InvokeKind,
    ProjectLibraryError,
};

const PROJECT: &str = "Type=OleDll\r\nClass=Class1; Class1.cls\r\nStartup=\"(None)\"\r\n\
     Name=\"Project1\"\r\nCompilationType=-1\r\n";
const HEADER: &str = "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\n  \
     Persistable = 0  'NotPersistable\r\n  DataBindingBehavior = 0  'vbNone\r\n  \
     DataSourceBehavior  = 0  'vbNone\r\n  MTSTransactionMode  = 0  'NotAnMTSObject\r\nEND\r\n";
const VARIABLES: &str = "Public Count As Integer\r\nPrivate Hidden As Long\r\n";

fn class(name: &str, members: &str) -> String {
    format!(
        "{HEADER}Attribute VB_Name = \"{name}\"\r\nAttribute VB_GlobalNameSpace = False\r\n\
         Attribute VB_Creatable = True\r\nAttribute VB_PredeclaredId = False\r\n\
         Attribute VB_Exposed = True\r\n{members}"
    )
}

/// A project whose first build is kept as `old.dll`.
fn earlier(test: &str) -> (Folder, Vec<u8>) {
    let folder = Folder::new(test);
    folder.write("p.vbp", PROJECT);
    folder.write("Class1.cls", &class("Class1", VARIABLES));
    let output = build(&folder.input("p.vbp")).unwrap();
    let file = std::fs::read(&output).unwrap();
    std::fs::write(folder.path.join("old.dll"), &file).unwrap();
    std::fs::remove_file(output).unwrap();
    (folder, file)
}

fn compatible_with(folder: &Folder, mode: u8, file: &str, project: &str) -> BuildInput {
    folder.write(
        "p.vbp",
        &format!("{project}CompatibleMode=\"{mode}\"\r\nCompatibleEXE32=\"{file}\"\r\n"),
    );
    let mut input = folder.input("p.vbp");
    // A library made anew would take this identifier.
    input.library_id = Some([0x6B; 16]);
    input
}

fn failure(input: &BuildInput) -> BuildError {
    build(input).expect_err("the project must be refused")
}

fn library_error(input: &BuildInput) -> ProjectLibraryError {
    match failure(input) {
        BuildError::TypeLibrary(PlainLibraryError::Library(error)) => error,
        other => panic!("{other:?}"),
    }
}

fn incompatibility(input: &BuildInput) -> Incompatibility {
    match library_error(input) {
        ProjectLibraryError::Compatible(CompatibleError::Compatibility(
            CompatibilityError::Incompatible(found),
        )) => found,
        other => panic!("{other:?}"),
    }
}

fn unsupported(input: &BuildInput) -> (Unsupported, String) {
    match failure(input) {
        BuildError::Unsupported { part, name } => (part, name),
        other => panic!("{other:?}"),
    }
}

/// The registration data of the DLL: the project's record, then the class's.
fn registration(library: u8, major: u8, class: u8, interface: u8) -> Vec<u8> {
    let mut data = vec![0; 0xA8];
    for (at, value) in [
        (0x00, 0x48u32),
        (0x04, 0x30),
        (0x08, 0x40),
        (0x4C, 0x90),
        (0x54, 2),
        (0x6C, 1),
        (0x70, 0x98),
    ] {
        data[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
    data[0x10..0x20].fill(library);
    data[0x26] = major;
    data[0x30..0x38].copy_from_slice(b"Project1");
    data[0x5C..0x6C].fill(class);
    data[0x80..0x82].copy_from_slice(&0x1000u16.to_le_bytes());
    data[0x90..0x96].copy_from_slice(b"Class1");
    data[0x98..0xA8].fill(interface);
    data
}

fn occurrences(data: &[u8], wanted: &[u8]) -> usize {
    data.windows(wanted.len()).filter(|&window| window == wanted).count()
}

/// `file` with every run of sixteen bytes `from` turned into `to`.
fn renamed(file: &[u8], from: u8, to: u8) -> Vec<u8> {
    let mut file = file.to_vec();
    let mut at = 0;
    while at + 16 <= file.len() {
        if file[at..at + 16] == [from; 16] {
            file[at..at + 16].fill(to);
            at += 16;
        } else {
            at += 1;
        }
    }
    file
}

fn output(input: &BuildInput) -> (PathBuf, Vec<u8>) {
    let output = build(input).unwrap();
    let file = std::fs::read(&output).unwrap();
    (output, file)
}

#[test]
fn an_unchanged_class_keeps_every_identifier() {
    let (folder, first) = earlier("same_binary");
    let (path, second) = output(&compatible_with(&folder, 2, "old.dll", PROJECT));
    // Only the identifier made for the build differs: the third then, the sixth now.
    assert_eq!(occurrences(&second, &[0xA6; 16]), 1);
    assert_eq!(renamed(&second, 0xA6, 0xA3), first);
    assert_eq!(occurrences(&second, &registration(0x5A, 1, 0xA1, 0xA2)), 1);

    // The component may be the very file the build writes.
    let name = path.file_name().unwrap().to_string_lossy().into_owned();
    let (_, third) = output(&compatible_with(&folder, 2, &name, PROJECT));
    assert_eq!(renamed(&third, 0xA9, 0xA3), first);
}

#[test]
fn project_compatibility_keeps_the_library_and_class_identifiers() {
    let (folder, _) = earlier("same_project");
    let (_, second) = output(&compatible_with(&folder, 1, "old.dll", PROJECT));
    // The next major version, with a new interface.
    assert_eq!(occurrences(&second, &registration(0x5A, 2, 0xA1, 0xA5)), 1);
    let mut interfaces = 16u32.to_le_bytes().to_vec();
    interfaces.extend([0xA5; 16]);
    let resources = Image::read(&second).resources();
    assert!(resources.iter().any(|(_, _, data)| *data == interfaces));
    assert_eq!(occurrences(&second, &[0xA2; 16]), 0);
}

#[test]
fn a_class_that_lost_a_member_is_incompatible() {
    let (folder, _) = earlier("lost_member");
    folder.write("Class1.cls", &class("Class1", "Private Hidden As Long\r\n"));
    let input = compatible_with(&folder, 2, "old.dll", PROJECT);
    assert_eq!(
        incompatibility(&input),
        Incompatibility::MissingMember {
            owner: "_Class1".to_owned(),
            member: "Count".to_owned(),
            invoke: InvokeKind::PropertyGet,
        }
    );
    assert!(!folder.path.join("Project1.dll").exists());
}

#[test]
fn another_project_name_is_incompatible() {
    let (folder, _) = earlier("other_name");
    let project = PROJECT.replace("Project1", "Project2");
    assert_eq!(
        incompatibility(&compatible_with(&folder, 2, "old.dll", &project)),
        Incompatibility::ProjectName {
            earlier: "Project1".to_owned(),
            current: "Project2".to_owned(),
        }
    );
}

#[test]
fn a_missing_class_is_incompatible() {
    let (folder, _) = earlier("other_class");
    folder.write("Class1.cls", &class("Other", VARIABLES));
    let project = PROJECT.replace("Class=Class1;", "Class=Other;");
    assert_eq!(
        incompatibility(&compatible_with(&folder, 2, "old.dll", &project)),
        Incompatibility::MissingClass { name: "Class1".to_owned() }
    );
}

#[test]
fn a_grown_class_would_answer_to_its_earlier_interface_too() {
    let (folder, _) = earlier("grown");
    folder.write("Class1.cls", &class("Class1", &format!("{VARIABLES}Public More As Byte\r\n")));
    assert_eq!(
        unsupported(&compatible_with(&folder, 2, "old.dll", PROJECT)),
        (Unsupported::ServerEarlierInterfaces, "Class1".to_owned())
    );
}

#[test]
fn a_file_without_a_type_library_cannot_be_loaded() {
    let (folder, _) = earlier("no_library");
    for mode in [1, 2] {
        folder.write("bad.dll", "MZ");
        let error = library_error(&compatible_with(&folder, mode, "bad.dll", PROJECT));
        assert_eq!(error, ProjectLibraryError::UnloadableCompatibleFile);
        assert_eq!(error.number(), Some(0x800A_C44F));
    }
}

#[test]
fn a_library_file_has_no_identifiers_to_stay_binary_compatible_with() {
    let (folder, first) = earlier("bare_library");
    let library = Image::read(&first)
        .resources()
        .into_iter()
        .find(|(_, _, data)| data.starts_with(b"MSFT"))
        .unwrap()
        .2;
    std::fs::write(folder.path.join("old.tlb"), library).unwrap();
    assert_eq!(
        library_error(&compatible_with(&folder, 2, "old.tlb", PROJECT)),
        ProjectLibraryError::Earlier(EarlierError::MissingInformation)
    );
}

#[test]
fn a_16_bit_component_is_not_read() {
    let (folder, _) = earlier("sixteen_bit");
    let mut file = vec![0; 0x42];
    file[..2].copy_from_slice(b"MZ");
    file[0x3C] = 0x40;
    file[0x40..].copy_from_slice(b"NE");
    std::fs::write(folder.path.join("old16.dll"), file).unwrap();
    let path = folder.path.join("old16.dll").to_string_lossy().into_owned();
    assert_eq!(
        unsupported(&compatible_with(&folder, 2, "old16.dll", PROJECT)),
        (Unsupported::CompatibleComponent, path)
    );
}
