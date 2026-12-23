//! Programs whose projects hold class modules.

#[path = "build_support/mod.rs"]
mod build_support;

use build_support::*;
use vb6_make::build::{build, BuildError, Unsupported};

const PROJECT: &str = "Type=Exe\r\nClass=Class1; Class1.cls\r\nModule=Module1; Module1.bas\r\n\
     Startup=\"Sub Main\"\r\nName=\"Project1\"\r\nCompilationType=-1\r\n";
const MODULE: &str = "Attribute VB_Name = \"Module1\"\r\nSub Main()\r\nEnd Sub\r\n";
const HEADER: &str = "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\n  \
     Persistable = 0  'NotPersistable\r\n  DataBindingBehavior = 0  'vbNone\r\n  \
     DataSourceBehavior  = 0  'vbNone\r\n  MTSTransactionMode  = 0  'NotAnMTSObject\r\nEND\r\n";
const ATTRIBUTES: &str = "Attribute VB_Name = \"Class1\"\r\n\
     Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = True\r\n\
     Attribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n";

const COCLASS: [u8; 16] = [
    0x2A, 0x3D, 0xFB, 0xFC, 0xFA, 0xA0, 0x68, 0x10, 0xA7, 0x38, 0x08, 0x00, 0x2B, 0x33, 0x71, 0xB5,
];
const EVENTS: [u8; 16] = [
    0x21, 0x3D, 0xFB, 0xFC, 0xFA, 0xA0, 0x68, 0x10, 0xA7, 0x38, 0x08, 0x00, 0x2B, 0x33, 0x71, 0xB5,
];

fn folder(test: &str, project: &str, class: &str) -> Folder {
    let folder = Folder::new(test);
    folder.write("p.vbp", project);
    folder.write("Module1.bas", MODULE);
    folder.write("Class1.cls", class);
    folder
}

fn built(folder: &Folder) -> Image {
    Image::read(&std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap())
}

/// The record at `address` with the addresses it holds at `pointers` taken out.
fn record(image: &Image, address: u32, length: usize, pointers: &[usize]) -> (Vec<u8>, Vec<u32>) {
    let mut bytes = image.at(address, length).to_vec();
    assert_eq!(bytes.len(), length);
    let addresses = pointers
        .iter()
        .map(|&at| {
            let found = dword(&bytes, at);
            assert!(image.contains(found), "no address at {at:#x}: {found:#x}");
            bytes[at..at + 4].fill(0);
            found
        })
        .collect();
    (bytes, addresses)
}

fn bytes(length: usize, fields: &[(usize, &[u8])]) -> Vec<u8> {
    let mut bytes = vec![0; length];
    for &(at, value) in fields {
        bytes[at..at + value.len()].copy_from_slice(value);
    }
    bytes
}

#[test]
fn a_program_with_one_empty_class() {
    let folder = folder("one_class", PROJECT, &format!("{HEADER}{ATTRIBUTES}"));
    let image = built(&folder);

    let header = dword(image.at(image.entry, 5), 1);
    // No module has a designer, there are no components and no class is loaded.
    assert_eq!(image.at(header + 0x44, 6), [0; 6]);
    let object_table = image.dword(image.dword(header + 0x30) + 4);
    assert_eq!(word(image.at(object_table + 0x2A, 2), 0), 2);
    let descriptors = image.dword(object_table + 0x30);

    // The class is listed first, so it is the first object.
    let (descriptor, at) = record(&image, descriptors, 0x30, &[0x00, 0x08, 0x18]);
    let expected = bytes(
        0x30,
        &[
            (0x04, &[0xFF; 4]),
            (0x24, &1252u32.to_le_bytes()),
            (0x28, &0x0011_8003u32.to_le_bytes()),
        ],
    );
    assert_eq!(descriptor, expected);
    let (info, name) = (at[0], at[2]);
    assert_eq!(image.at(name, 7), b"Class1\0");

    assert_eq!(word(image.at(info, 2), 0), 1);
    assert_eq!(word(image.at(info + 2, 2), 0), 0, "the object's index");
    assert_eq!(image.dword(info + 4), object_table);
    assert_eq!(image.dword(info + 0x18), descriptors);
    let private = image.dword(info + 0x0C);

    // The optional part of the object information, from 0x38 on.
    // The pointers of 0x3C, 0x44, 0x4C, 0x54, 0x5C, 0x68 and 0x6C.
    let pointers = [0x04, 0x0C, 0x14, 0x1C, 0x24, 0x30, 0x34];
    let (optional, at) = record(&image, info + 0x38, 0x40, &pointers);
    let expected = bytes(
        0x40,
        &[
            (0x00, &[1]),
            (0x10, &[1]),
            (0x20, &[1]),
            (0x2C, &[0x0C]),
            (0x2E, &[0x10]),
        ],
    );
    assert_eq!(optional, expected);
    let [link, coclass, _sources, interface, controls, _links, link_block] = at[..] else {
        unreachable!()
    };
    assert_eq!(image.at(link, 16), [0xA1; 16]);
    assert_eq!(image.at(image.dword(coclass), 16), COCLASS);
    assert_eq!(image.at(image.dword(interface), 16), [0xA2; 16]);
    assert_eq!(image.at(link_block + 0x0C, 4), [0; 4]);

    // The one event source is the class itself.
    let (control, at) = record(&image, controls, 0x28, &[0x08, 0x18, 0x20]);
    let expected = bytes(
        0x28,
        &[
            (0x00, &0x40u16.to_le_bytes()),
            (0x02, &2u16.to_le_bytes()),
            (0x04, &[0xFF; 4]),
            (0x0C, &[0xFF; 4]),
            (0x24, &[0xFF; 4]),
        ],
    );
    assert_eq!(control, expected);
    assert_eq!(image.at(at[0], 16), EVENTS);
    assert_eq!(image.at(at[2], 6), b"Class\0");

    let (object, at) = record(&image, private, 0x40, &[0x04]);
    let expected = bytes(0x40, &[(0x08, &[0xFF; 4]), (0x38, &[0x3C]), (0x3C, &[4, 1])]);
    // The member arrays are empty but each has a place.
    let arrays = [0x18, 0x20, 0x24, 0x28];
    let mut object = object;
    for at in arrays {
        assert!(image.contains(dword(&object, at)));
        object[at..at + 4].fill(0);
    }
    assert_eq!(object, expected);
    assert_eq!(at, [info]);
}

#[test]
fn each_build_has_its_own_identifiers() {
    let folder = folder("class_identifiers", PROJECT, &format!("{HEADER}{ATTRIBUTES}"));
    let identifiers = |image: &Image| {
        let header = dword(image.at(image.entry, 5), 1);
        let object_table = image.dword(image.dword(header + 0x30) + 4);
        let info = image.dword(image.dword(object_table + 0x30));
        let interface = image.dword(image.dword(info + 0x54));
        (image.at(image.dword(info + 0x3C), 16).to_vec(), image.at(interface, 16).to_vec())
    };
    assert_eq!(identifiers(&built(&folder)), (vec![0xA1; 16], vec![0xA2; 16]));
    std::fs::remove_file(folder.path.join("p.exe")).unwrap();
    assert_eq!(identifiers(&built(&folder)), (vec![0xA3; 16], vec![0xA4; 16]));
}

#[test]
fn modules_and_classes_are_objects_in_the_project_files_order() {
    let project = PROJECT.replace(
        "Class=Class1; Class1.cls\r\nModule=Module1; Module1.bas\r\n",
        "Module=Module1; Module1.bas\r\nClass=Class1; Class1.cls\r\n",
    );
    let folder = folder("class_second", &project, &format!("{HEADER}{ATTRIBUTES}"));
    let image = built(&folder);
    let header = dword(image.at(image.entry, 5), 1);
    let object_table = image.dword(image.dword(header + 0x30) + 4);
    let descriptors = image.dword(object_table + 0x30);
    for (index, name) in [(0, "Module1\0"), (1, "Class1\0\0")] {
        let address = image.dword(descriptors + 0x30 * index + 0x18);
        assert_eq!(image.at(address, name.len()), name.as_bytes());
    }
}

fn refused(test: &str, project: &str, class: &str) -> BuildError {
    let folder = folder(test, project, class);
    let error = build(&folder.input("p.vbp")).unwrap_err();
    assert!(!folder.path.join("p.exe").exists());
    error
}

#[test]
fn a_header_that_says_more_than_a_private_class_does_is_refused() {
    let headers = [
        ("none", String::new()),
        ("unfinished", HEADER.replace("END\r\n", "")),
        ("version", HEADER.replace("1.0", "2.0")),
        ("multi_use", HEADER.replace("-1  'True", "0  'False")),
        ("persistable", HEADER.replace("Persistable = 0", "Persistable = 1")),
        ("binding", HEADER.replace("DataBindingBehavior = 0", "DataBindingBehavior = 1")),
        ("source", HEADER.replace("DataSourceBehavior  = 0", "DataSourceBehavior  = 1")),
        ("transaction", HEADER.replace("MTSTransactionMode  = 0", "MTSTransactionMode  = 2")),
        ("unknown", HEADER.replace("Persistable", "Other")),
        ("no_value", HEADER.replace("Persistable = 0", "Persistable")),
    ];
    for (test, header) in headers {
        let error = refused(test, PROJECT, &format!("{header}{ATTRIBUTES}"));
        assert!(
            matches!(&error, BuildError::Unsupported { part: Unsupported::ClassHeader, name } if name == "Class1"),
            "{test}: {error:?}"
        );
    }
}

#[test]
fn a_class_with_a_public_variable_holds_it_in_each_instance() {
    let folder = folder(
        "public_variable",
        PROJECT,
        &format!("{HEADER}{ATTRIBUTES}Public n As Long\r\n"),
    );
    let image = built(&folder);
    let header = dword(image.at(image.entry, 5), 1);
    let object_table = image.dword(image.dword(header + 0x30) + 4);
    let info = image.dword(image.dword(object_table + 0x30));
    let private = image.dword(info + 0x0C);
    // The 0x34 bytes every instance starts with, the Long and two pointers.
    assert_eq!(image.dword(private + 0x38), 0x34 + 4 + 8);
}

#[test]
fn a_class_with_a_member_is_refused() {
    let class = format!("{HEADER}{ATTRIBUTES}Public n As String * 4\r\n");
    let error = refused("member", PROJECT, &class);
    let BuildError::Source { module, errors } = error else {
        panic!("{error:?}");
    };
    assert_eq!(module, "Class1");
    let messages: Vec<_> = errors.iter().filter_map(|error| error.message()).collect();
    assert_eq!(
        messages,
        ["Constants, fixed-length strings, arrays, user-defined types and Declare statements \
          not allowed as Public members of object modules"]
    );
}

#[test]
fn a_class_named_main_is_refused() {
    let class = format!("{HEADER}{}", ATTRIBUTES.replace("\"Class1\"", "\"Main\""));
    let error = refused("class_main", PROJECT, &class);
    assert!(matches!(
        error,
        BuildError::Unsupported { part: Unsupported::ClassNamedMain, name } if name == "Main"
    ));
}

#[test]
fn a_class_needs_new_identifiers() {
    let folder = folder("no_identifier", PROJECT, &format!("{HEADER}{ATTRIBUTES}"));
    let mut input = folder.input("p.vbp");
    input.new_identifier = || None;
    assert!(matches!(build(&input), Err(BuildError::NoIdentifier)));
    assert!(!folder.path.join("p.exe").exists());
}

#[test]
fn saving_after_a_build_keeps_the_class_line() {
    let project = format!("{PROJECT}AutoIncrementVer=1\r\nRevisionVer=1\r\n");
    let folder = folder("class_saved", &project, &format!("{HEADER}{ATTRIBUTES}"));
    built(&folder);
    let saved = std::fs::read_to_string(folder.path.join("p.vbp")).unwrap();
    let members: Vec<&str> = saved
        .lines()
        .filter(|line| line.starts_with("Class=") || line.starts_with("Module="))
        .collect();
    assert_eq!(members, ["Class=Class1; Class1.cls", "Module=Module1; Module1.bas"]);
}
