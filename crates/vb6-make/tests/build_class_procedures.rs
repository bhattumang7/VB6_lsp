//! Programs whose private classes have procedures, and `Static` and `Friend` ones.

mod build_support;

use build_support::*;
use vb6_make::build::{build, BuildError, Unsupported};
use vb6_compile::CompileError;

const PROJECT: &str = "Type=Exe\r\nClass=Class1; Class1.cls\r\nModule=Module1; Module1.bas\r\n\
     Startup=\"Sub Main\"\r\nName=\"Project1\"\r\nCompilationType=-1\r\n";
const MODULE: &str = "Attribute VB_Name = \"Module1\"\r\nSub Main()\r\nEnd Sub\r\n";
const CLASS: &str = "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\n  \
     Persistable = 0  'NotPersistable\r\n  DataBindingBehavior = 0  'vbNone\r\n  \
     DataSourceBehavior  = 0  'vbNone\r\n  MTSTransactionMode  = 0  'NotAnMTSObject\r\nEND\r\n\
     Attribute VB_Name = \"Class1\"\r\n\
     Attribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = True\r\n\
     Attribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n";

fn folder(test: &str, module: &str, procedures: &str) -> Folder {
    let folder = Folder::new(test);
    folder.write("p.vbp", PROJECT);
    folder.write("Module1.bas", module);
    folder.write("Class1.cls", &format!("{CLASS}{procedures}"));
    folder
}

#[test]
fn a_private_class_with_subs_lists_the_public_ones_by_name() {
    let procedures = "Private Sub Hidden()\r\nEnd Sub\r\nPublic Sub Go()\r\nEnd Sub\r\n";
    let folder = folder("class_subs", MODULE, procedures);
    let path = build(&folder.input("p.vbp")).unwrap();
    let image = Image::read(&std::fs::read(path).unwrap());

    let header = dword(image.at(image.entry, 5), 1);
    let object_table = image.dword(image.dword(header + 0x30) + 4);
    let descriptor = image.dword(object_table + 0x30);
    assert_eq!(image.dword(descriptor + 0x1C), 2);
    let names = image.dword(descriptor + 0x20);
    assert_eq!(image.dword(names), 0);
    assert_eq!(image.at(image.dword(names + 4), 3), b"Go\0");

    // The object information counts both procedures and both entries of the function table.
    let info = image.dword(descriptor);
    assert_eq!(word(image.at(info + 0x20, 2), 0), 2);
    assert_eq!(word(image.at(info + 0x60, 2), 0), 2);
}

#[test]
fn parameters_functions_and_properties_are_listed_by_name() {
    let procedures = "Public Function Twice(ByVal n As Long) As Long\r\nEnd Function\r\n\
         Public Property Get Size() As Long\r\nEnd Property\r\n\
         Public Property Let Size(ByVal value As Long)\r\nEnd Property\r\n";
    let folder = folder("class_functions", MODULE, procedures);
    let path = build(&folder.input("p.vbp")).unwrap();
    let image = Image::read(&std::fs::read(path).unwrap());

    let header = dword(image.at(image.entry, 5), 1);
    let object_table = image.dword(image.dword(header + 0x30) + 4);
    let descriptor = image.dword(object_table + 0x30);
    assert_eq!(image.dword(descriptor + 0x1C), 3);
    let names = image.dword(descriptor + 0x20);
    for (index, name) in [(0, &b"Twice\0"[..]), (1, b"Size\0"), (2, b"Size\0")] {
        assert_eq!(image.at(image.dword(names + 4 * index), name.len()), name, "{index}");
    }
    let info = image.dword(descriptor);
    assert_eq!(word(image.at(info + 0x20, 2), 0), 3);
    assert_eq!(word(image.at(info + 0x60, 2), 0), 3);
}

#[test]
fn a_friend_or_static_procedure_of_a_class_is_refused() {
    for (test, procedure) in [
        ("class_friend", "Friend Sub Go()\r\nEnd Sub\r\n"),
        ("class_static", "Public Static Sub Go()\r\nEnd Sub\r\n"),
    ] {
        let folder = folder(test, MODULE, procedure);
        let error = build(&folder.input("p.vbp")).unwrap_err();
        assert!(
            matches!(
                &error,
                BuildError::Compile(CompileError::Unsupported(
                    vb6_compile::Unsupported::ClassMember { module }
                )) if module == "Class1"
            ),
            "{test}: {error:?}"
        );
        assert!(!folder.path.join("p.exe").exists());
    }
}

#[test]
fn a_static_procedure_of_a_standard_module_is_refused() {
    let module = "Attribute VB_Name = \"Module1\"\r\nStatic Sub Main()\r\nEnd Sub\r\n";
    let folder = folder("module_static", module, "");
    let error = build(&folder.input("p.vbp")).unwrap_err();
    assert!(
        matches!(
            &error,
            BuildError::Unsupported { part: Unsupported::StaticProcedure, name } if name == "Module1"
        ),
        "{error:?}"
    );
    assert!(!folder.path.join("p.exe").exists());
}

#[test]
fn a_private_class_that_handles_its_events_is_built() {
    let procedures = "Private Sub Class_Initialize()\r\nEnd Sub\r\n\
         Private Sub Class_Terminate()\r\nEnd Sub\r\n";
    let folder = folder("class_events", MODULE, procedures);
    let path = build(&folder.input("p.vbp")).unwrap();
    let image = Image::read(&std::fs::read(path).unwrap());

    let header = dword(image.at(image.entry, 5), 1);
    let object_table = image.dword(image.dword(header + 0x30) + 4);
    let descriptor = image.dword(object_table + 0x30);
    assert_eq!(image.dword(descriptor + 0x1C), 2);
    let names = image.dword(descriptor + 0x20);
    assert_eq!([image.dword(names), image.dword(names + 4)], [0, 0]);

    let info = image.dword(descriptor);
    assert_eq!(word(image.at(info + 0x20, 2), 0), 2);
    assert_eq!(word(image.at(info + 0x60, 2), 0), 2);
    // The descriptor of the handler of `Initialize` alone is flagged.
    let table = image.dword(info + 0x24);
    let flags = [0, 4].map(|at| word(image.at(image.dword(table + at) + 0x0C, 2), 0));
    assert_eq!(flags, [0x20, 0]);
}
