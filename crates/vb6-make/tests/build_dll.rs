//! ActiveX DLLs of one public `MultiUse` class.

#[path = "build_support/mod.rs"]
mod build_support;

use build_support::*;
use vb6_compile::{CompileError, Unsupported as CompileUnsupported};
use vb6_make::build::{
    build, plain_class_library, BuildError, LibraryClass, LibraryProject, PlainLibraryError,
    Unsupported,
};
use vb6_make::options::Rejection;
use vb6_typelib::write::{
    Attributes, Guid, Parameter, Passing, ProcedureDeclaration, ProcedureKind, ProjectLibraryError,
    NamedType, ProjectType, TypeDesc, UserType, UserTypeBody, VariableDeclaration, Visibility,
};

const PROJECT: &str = "Type=OleDll\r\nClass=Class1; Class1.cls\r\nStartup=\"(None)\"\r\n\
     Name=\"Project1\"\r\nCompilationType=-1\r\n";
const HEADER: &str = "VERSION 1.0 CLASS\r\nBEGIN\r\n  MultiUse = -1  'True\r\n  \
     Persistable = 0  'NotPersistable\r\n  DataBindingBehavior = 0  'vbNone\r\n  \
     DataSourceBehavior  = 0  'vbNone\r\n  MTSTransactionMode  = 0  'NotAnMTSObject\r\nEND\r\n";

fn class(name: &str, creatable: &str, exposed: &str) -> String {
    format!(
        "{HEADER}Attribute VB_Name = \"{name}\"\r\nAttribute VB_GlobalNameSpace = False\r\n\
         Attribute VB_Creatable = {creatable}\r\nAttribute VB_PredeclaredId = False\r\n\
         Attribute VB_Exposed = {exposed}\r\n"
    )
}

fn folder(test: &str, project: &str, files: &[(&str, &str)]) -> Folder {
    let folder = Folder::new(test);
    folder.write("p.vbp", project);
    for (name, text) in files {
        folder.write(name, text);
    }
    folder
}

fn failure(test: &str, project: &str, files: &[(&str, &str)]) -> BuildError {
    let folder = folder(test, project, files);
    build(&folder.input("p.vbp")).expect_err("the project must be refused")
}

fn refused(test: &str, project: &str, files: &[(&str, &str)]) -> (Unsupported, String) {
    match failure(test, project, files) {
        BuildError::Unsupported { part, name } => (part, name),
        other => panic!("{test}: {other:?}"),
    }
}

/// How often `wanted` occurs in `data`.
fn occurrences(data: &[u8], wanted: &[u8]) -> usize {
    data.windows(wanted.len()).filter(|&window| window == wanted).count()
}

/// The registration data of the DLL: the project's record, then the class's.
fn registration() -> Vec<u8> {
    let mut data = vec![0; 0xA8];
    for (at, value) in [
        // Where the class's record is; the project's name and help directory.
        (0x00, 0x48u32),
        (0x04, 0x30),
        (0x08, 0x40),
        // The class: its name, creation and position among the modules.
        (0x4C, 0x90),
        (0x54, 2),
        (0x58, 0),
        // One interface, no source interface.
        (0x6C, 1),
        (0x70, 0x98),
    ] {
        data[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
    data[0x10..0x20].fill(0x5A);
    // Version 1.0.
    data[0x26] = 1;
    data[0x30..0x38].copy_from_slice(b"Project1");
    data[0x5C..0x6C].fill(0xA1);
    data[0x80..0x82].copy_from_slice(&0x1000u16.to_le_bytes());
    data[0x90..0x96].copy_from_slice(b"Class1");
    data[0x98..0xA8].fill(0xA2);
    data
}

#[test]
fn a_dll_of_one_class_is_built() {
    let folder = folder("dll_built", PROJECT, &[("Class1.cls", &class("Class1", "True", "True"))]);
    let output = build(&folder.input("p.vbp")).unwrap();
    assert!(output.with_extension("lib").is_file());
    assert!(output.with_extension("exp").is_file());
    let file = std::fs::read(&output).unwrap();
    let image = Image::read(&file);
    assert_eq!(image.characteristics & 0x2000, 0x2000, "a library");

    // The identifiers in the order they are made: the class's, then what the library asks for.
    let mut made = 0xA1u8;
    let library = plain_class_library(
        &LibraryProject {
            name: "Project1",
            library_id: [0x5A; 16],
            description: None,
            help_file: None,
            help_context: 0,
        },
        &[LibraryClass {
            name: "Class1",
            class_id: [0xA1; 16],
            description: None,
            help_context: 0,
            variables: &[],
            procedures: &[],
            types: &[],
        }],
        encoding_rs::WINDOWS_1252,
        &mut || {
            made += 1;
            Guid([made; 16])
        },
    )
    .unwrap();
    assert_eq!(library.records[0].interface_ids, [Guid([0xA2; 16])]);
    // The resources whose types are names: the type library and the class's interface list.
    let resources = image.resources();
    let named: Vec<_> = resources
        .iter()
        .filter(|(kind, _, _)| kind & 0x8000_0000 != 0)
        .map(|(_, name, data)| (*name, data.clone()))
        .collect();
    let mut interfaces = 16u32.to_le_bytes().to_vec();
    interfaces.extend([0xA2; 16]);
    assert_eq!(named, [(1, library.file.clone()), (1, interfaces)]);

    assert_eq!(occurrences(&file, &registration()), 1);
    // The descriptor of a public class, and the identifiers its records hold.
    assert_eq!(occurrences(&file, &0x0011_8803u32.to_le_bytes()), 1);
    assert_eq!(occurrences(&file, &0x0011_8003u32.to_le_bytes()), 0);
    let build_id = [made + 1; 16];
    let text = image.sections.iter().find(|section| section.name == ".text").unwrap();
    assert_eq!(occurrences(&text.data, &build_id), 1);
    // The interface: one record the object information leads to, and the registration's list.
    assert_eq!(occurrences(&text.data, &[0xA2; 16]), 2);

    let version: Vec<_> = resources.iter().filter(|(kind, _, _)| *kind == 16).collect();
    assert_eq!(occurrences(&version[0].2, &utf16("OLESelfRegister")), 1);
}

#[test]
fn what_describes_a_dll_is_in_its_library_and_registration() {
    let project = format!(
        "{PROJECT}Description=\"About the project\"\r\nHelpFile=\"help\\a.chm\"\r\n\
         HelpContextID=\"5\"\r\n"
    );
    let text = class("Class1", "True", "True")
        + "Attribute VB_Description = \"The class\"\r\nAttribute VB_HelpID = 9\r\n";
    let folder = folder("dll_described", &project, &[("Class1.cls", &text)]);
    let file = std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap();

    let mut made = 0xA1u8;
    let library = plain_class_library(
        &LibraryProject {
            name: "Project1",
            library_id: [0x5A; 16],
            description: Some("About the project"),
            help_file: Some("help\\a.chm"),
            help_context: 5,
        },
        &[LibraryClass {
            name: "Class1",
            class_id: [0xA1; 16],
            description: Some("The class"),
            help_context: 9,
            variables: &[],
            procedures: &[],
            types: &[],
        }],
        encoding_rs::WINDOWS_1252,
        &mut || {
            made += 1;
            Guid([made; 16])
        },
    )
    .unwrap();
    let resources = Image::read(&file).resources();
    let libraries = resources.iter().filter(|(_, _, data)| *data == library.file).count();
    assert_eq!(libraries, 1);

    let mut data = vec![0; 0xCA];
    for (at, value) in [
        // The class's record; the name, help directory and description of the project.
        (0x00, 0x60u32),
        (0x04, 0x30),
        (0x08, 0x58),
        (0x0C, 0x40),
        // The class: its name, description, creation and position among the modules.
        (0x64, 0xA8),
        (0x68, 0xC0),
        (0x6C, 2),
        (0x70, 0),
        // One interface, no source interface.
        (0x84, 1),
        (0x88, 0xB0),
    ] {
        data[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
    data[0x10..0x20].fill(0x5A);
    data[0x26] = 1;
    data[0x30..0x38].copy_from_slice(b"Project1");
    data[0x40..0x51].copy_from_slice(b"About the project");
    data[0x58..0x5C].copy_from_slice(b"help");
    data[0x74..0x84].fill(0xA1);
    data[0x98..0x9A].copy_from_slice(&0x1000u16.to_le_bytes());
    data[0xA8..0xAE].copy_from_slice(b"Class1");
    data[0xB0..0xC0].fill(0xA2);
    data[0xC0..0xC9].copy_from_slice(b"The class");
    assert_eq!(occurrences(&file, &data), 1);
}

#[test]
fn a_dll_without_a_creatable_public_class_has_no_component() {
    for (test, creatable, exposed) in
        [("dll_private_only", "True", "False"), ("dll_uncreatable_only", "False", "True")]
    {
        let error = failure(test, PROJECT, &[("Class1.cls", &class("Class1", creatable, exposed))]);
        assert!(
            matches!(error, BuildError::Rejected(Rejection::NoCreatableComponent)),
            "{test}: {error:?}"
        );
    }
}

fn variable(name: &str, visibility: Visibility, ty: ProjectType) -> VariableDeclaration {
    VariableDeclaration {
        name: name.to_owned(),
        visibility,
        ty,
        with_events: false,
        attributes: Attributes::default(),
    }
}

/// The library of the one class with `variables`, with the identifiers a test build gives out.
fn library_of(variables: &[VariableDeclaration]) -> Vec<u8> {
    library_with(variables, &[])
}

/// [`library_of`] for a class that also has `procedures`.
fn library_with(
    variables: &[VariableDeclaration],
    procedures: &[ProcedureDeclaration],
) -> Vec<u8> {
    library_declaring(variables, procedures, &[])
}

/// [`library_with`] for a class that also has the `Public Enum`s `types`.
fn library_declaring(
    variables: &[VariableDeclaration],
    procedures: &[ProcedureDeclaration],
    types: &[UserType],
) -> Vec<u8> {
    let mut made = 0xA1u8;
    plain_class_library(
        &LibraryProject {
            name: "Project1",
            library_id: [0x5A; 16],
            description: None,
            help_file: None,
            help_context: 0,
        },
        &[LibraryClass {
            name: "Class1",
            class_id: [0xA1; 16],
            description: None,
            help_context: 0,
            variables,
            procedures,
            types,
        }],
        encoding_rs::WINDOWS_1252,
        &mut || {
            made += 1;
            Guid([made; 16])
        },
    )
    .unwrap()
    .file
}

#[test]
fn the_variables_of_a_public_class_are_in_its_library() {
    let text = class("Class1", "True", "True")
        + "Public a As Long\r\nPrivate b As Object\r\nPublic c As Variant\r\n";
    let folder = folder("dll_variables", PROJECT, &[("Class1.cls", &text)]);
    let file = std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap();

    let variables = [
        variable("a", Visibility::Public, TypeDesc::Simple(3)),
        variable("b", Visibility::Private, TypeDesc::Simple(9)),
        variable("c", Visibility::Public, TypeDesc::Simple(12)),
    ];
    let library = library_of(&variables);
    let resources = Image::read(&file).resources();
    let libraries = resources.iter().filter(|(_, _, data)| *data == library).count();
    assert_eq!(libraries, 1);
    // Registering the class does not depend on what it declares.
    assert_eq!(occurrences(&file, &registration()), 1);
}

#[test]
fn objects_arrays_and_fixed_length_strings_are_in_the_library_of_a_public_class() {
    let text = class("Class1", "True", "True")
        + "Public o As Object\r\nPrivate n() As Long\r\nPrivate s As String * 4\r\n\
           Private t(2) As String * 3\r\nPrivate v(1 To 2) As Object\r\nPublic k As Long\r\n";
    let folder = folder("dll_more_variables", PROJECT, &[("Class1.cls", &text)]);
    let file = std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap();

    let array = |element| TypeDesc::SafeArray(Box::new(TypeDesc::Simple(element)));
    let variables = [
        variable("o", Visibility::Public, TypeDesc::Simple(9)),
        variable("n", Visibility::Private, array(3)),
        variable("s", Visibility::Private, TypeDesc::Simple(8)),
        variable("t", Visibility::Private, array(8)),
        variable("v", Visibility::Private, array(9)),
        variable("k", Visibility::Public, TypeDesc::Simple(3)),
    ];
    let library = library_of(&variables);
    let resources = Image::read(&file).resources();
    assert_eq!(resources.iter().filter(|(_, _, data)| *data == library).count(), 1);
    assert_eq!(occurrences(&file, &registration()), 1);
}

#[test]
fn a_public_array_or_fixed_length_string_is_a_compile_error() {
    for (test, declaration) in [
        ("dll_var_array", "Public x() As Long"),
        ("dll_var_bounds", "Public x(3) As Long"),
        ("dll_var_fixed", "Public x As String * 4"),
    ] {
        let text = class("Class1", "True", "True") + declaration + "\r\n";
        match failure(test, PROJECT, &[("Class1.cls", &text)]) {
            BuildError::Source { module, errors } => {
                assert_eq!(module, "Class1", "{test}");
                let messages: Vec<_> = errors.iter().filter_map(|error| error.message()).collect();
                assert_eq!(
                    messages,
                    ["Constants, fixed-length strings, arrays, user-defined types and Declare \
                      statements not allowed as Public members of object modules"],
                    "{test}"
                );
            }
            other => panic!("{test}: {other:?}"),
        }
    }
}

#[test]
fn a_public_class_variable_of_another_type_is_refused() {
    let text = class("Class1", "True", "True") + "Public x As New Class1\r\n";
    let error = failure("dll_var_class", PROJECT, &[("Class1.cls", &text)]);
    let expected = CompileUnsupported::PublicClassVariable {
        module: "Class1".to_owned(),
        name: "x".to_owned(),
    };
    assert!(
        matches!(&error, BuildError::Compile(CompileError::Unsupported(part)) if *part == expected),
        "{error:?}"
    );
}

/// Builds a class with the public variables `names`, which its library must spell the same way.
fn check_spelled_as_declared(test: &str, names: &[&str]) {
    let declarations: String = names.iter().map(|name| format!("Public {name} As Long\r\n")).collect();
    let text = class("Class1", "True", "True") + &declarations;
    let folder = folder(test, PROJECT, &[("Class1.cls", &text)]);
    let file = std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap();
    let variables: Vec<_> =
        names.iter().map(|name| variable(name, Visibility::Public, TypeDesc::Simple(3))).collect();
    let library = library_of(&variables);
    let resources = Image::read(&file).resources();
    assert_eq!(resources.iter().filter(|(_, _, data)| *data == library).count(), 1);
}

#[test]
fn a_public_variable_named_like_the_word_b_is_spelled_as_declared() {
    check_spelled_as_declared("dll_spelling_word", &["b"]);
}

#[test]
fn a_second_public_variable_named_like_the_word_base_is_spelled_as_declared() {
    check_spelled_as_declared("dll_spelling_second", &["a", "base"]);
}

#[test]
fn a_public_variable_written_one_way_keeps_that_spelling() {
    let text = class("Class1", "True", "True")
        + "' b and BOUNDS\r\nRem b and BOUNDS\r\nPublic B As Long ' b\r\n\
           Public bounds As Long\r\n";
    let folder = folder("dll_spelling_kept", PROJECT, &[("Class1.cls", &text)]);
    let file = std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap();
    let variables = [
        variable("B", Visibility::Public, TypeDesc::Simple(3)),
        variable("bounds", Visibility::Public, TypeDesc::Simple(3)),
    ];
    let library = library_of(&variables);
    let resources = Image::read(&file).resources();
    assert_eq!(resources.iter().filter(|(_, _, data)| *data == library).count(), 1);
}

#[test]
fn a_dll_holds_one_public_creatable_class_and_nothing_else() {
    let first = class("Class1", "True", "True");
    let two = format!("{PROJECT}Class=Class2; Class2.cls\r\n");
    for (test, second, part) in [
        ("dll_two", class("Class2", "True", "True"), Unsupported::ServerSeveralClasses),
        ("dll_private", class("Class2", "True", "False"), Unsupported::ServerPrivateClass),
        ("dll_uncreatable", class("Class2", "False", "True"), Unsupported::ServerUncreatableClass),
    ] {
        let found = refused(test, &two, &[("Class1.cls", &first), ("Class2.cls", &second)]);
        assert_eq!(found, (part, "Class2".to_owned()), "{test}");
    }
    let project = format!("{PROJECT}Module=Module1; Module1.bas\r\n");
    let module = "Attribute VB_Name = \"Module1\"\r\n";
    assert_eq!(
        refused("dll_module", &project, &[("Class1.cls", &first), ("Module1.bas", module)]),
        (Unsupported::ServerStandardModule, "Module1".to_owned())
    );
}

#[test]
fn a_dll_class_says_that_it_is_multi_use_and_is_not_named_as_the_project() {
    let silent = class("Class1", "True", "True").replace("  MultiUse = -1  'True\r\n", "");
    assert_eq!(
        refused("dll_instancing", PROJECT, &[("Class1.cls", &silent)]),
        (Unsupported::ServerClassInstancing, "Class1".to_owned())
    );
    let project = PROJECT.replace("Name=\"Project1\"", "Name=\"class1\"");
    assert_eq!(
        refused("dll_named", &project, &[("Class1.cls", &class("Class1", "True", "True"))]),
        (Unsupported::ServerClassNamedAsProject, "Class1".to_owned())
    );
}

#[test]
fn settings_a_dll_is_not_made_with_are_refused() {
    let class = class("Class1", "True", "True");
    for (test, setting, part, name) in [
        ("dll_support", "ServerSupportFiles=1", Unsupported::ServerSupportFiles, ""),
        ("dll_licence", "RequireLicenseKey=\"-1\"", Unsupported::ServerLicenseKey, ""),
    ] {
        let project = format!("{PROJECT}{setting}\r\n");
        let found = refused(test, &project, &[("Class1.cls", &class)]);
        assert_eq!(found, (part, name.to_owned()), "{test}");
    }
}

#[test]
fn a_dll_without_a_compatible_file_to_compare_with_is_built_as_with_no_setting() {
    let class = class("Class1", "True", "True");
    let folder = folder("dll_uncompared", PROJECT, &[("Class1.cls", &class)]);
    // Without a mode it makes no difference whether the named file exists.
    folder.write("old.dll", "not a component");
    thread_local! {
        static MADE: std::cell::Cell<u8> = const { std::cell::Cell::new(0) };
    }
    let built = |settings: &str| {
        folder.write("p.vbp", &format!("{PROJECT}{settings}"));
        let mut input = folder.input("p.vbp");
        // The identifiers start over, so that the files can be compared.
        MADE.set(0);
        input.new_identifier = || {
            MADE.set(MADE.get() + 1);
            Some([MADE.get(); 16])
        };
        std::fs::read(build(&input).expect(settings)).unwrap()
    };
    let plain = built("");
    for settings in [
        // No mode: none written, zero, or a number that is no mode.
        "CompatibleEXE32=\"old.dll\"\r\n",
        "CompatibleEXE32=\"missing.dll\"\r\n",
        "CompatibleMode=\"0\"\r\n",
        "CompatibleMode=\"0\"\r\nCompatibleEXE32=\"old.dll\"\r\n",
        "CompatibleMode=\"3\"\r\nCompatibleEXE32=\"old.dll\"\r\n",
        "CompatibleMode=\"0\"\r\nCompatibleEXE32=\"old.dll\"\r\nVersionCompatible32=\"1\"\r\n",
        "CompatibleEXE32=\"old.dll\"\r\nVersionCompatible32=\"0\"\r\n",
        "VersionCompatible32=\"1\"\r\n",
        // Project compatibility with no file named.
        "CompatibleMode=\"1\"\r\n",
        "CompatibleMode=\"1\"\r\nCompatibleEXE32=\"\"\r\n",
    ] {
        assert!(built(settings) == plain, "{settings}");
    }
}

#[test]
fn a_dll_with_a_compatibility_mode_needs_a_file_it_can_compare_with() {
    let class = class("Class1", "True", "True");
    let folder = folder("dll_comparison", PROJECT, &[("Class1.cls", &class)]);
    folder.write("old.dll", "not a component");
    let failed = |settings: &str| {
        folder.write("p.vbp", &format!("{PROJECT}{settings}"));
        build(&folder.input("p.vbp")).expect_err(settings)
    };
    let full = |name: &str| {
        let path = folder.input("p.vbp").project_path.with_file_name(name);
        std::path::absolute(path).unwrap().to_string_lossy().into_owned()
    };
    for (settings, path) in [
        ("CompatibleMode=\"1\"\r\nCompatibleEXE32=\"missing.dll\"\r\n", full("missing.dll")),
        ("CompatibleMode=\"2\"\r\nCompatibleEXE32=\"missing.dll\"\r\n", full("missing.dll")),
        // Binary compatibility with no file named, also as an old project file says it.
        ("CompatibleMode=\"2\"\r\n", String::new()),
        ("CompatibleMode=\"2\"\r\nCompatibleEXE32=\"\"\r\n", String::new()),
        ("CompatibleEXE32=\"\"\r\nVersionCompatible32=\"1\"\r\n", String::new()),
    ] {
        match failed(settings) {
            BuildError::Rejected(rejection) => {
                assert_eq!(rejection, Rejection::CompatibleComponent(path), "{settings}");
            }
            other => panic!("{settings}: {other:?}"),
        }
    }
    for settings in [
        "CompatibleMode=\"1\"\r\nCompatibleEXE32=\"old.dll\"\r\n",
        "CompatibleMode=\"2\"\r\nCompatibleEXE32=\"old.dll\"\r\n",
        "CompatibleEXE32=\"old.dll\"\r\nVersionCompatible32=\"1\"\r\n",
    ] {
        match failed(settings) {
            BuildError::TypeLibrary(PlainLibraryError::Library(error)) => assert_eq!(
                error,
                ProjectLibraryError::UnloadableCompatibleFile,
                "{settings}"
            ),
            other => panic!("{settings}: {other:?}"),
        }
    }
}

/// A resource file with one resource of type `TYPELIB` under `id` and `language`.
fn resource_file(id: u16, language: u16) -> Vec<u8> {
    let mut file = Vec::new();
    let mut entry = |kind: &[u8], id: u16, language: u16, data: &[u8]| {
        let mut header = kind.to_vec();
        header.extend([0xFF, 0xFF]);
        header.extend(id.to_le_bytes());
        header.resize(header.len().next_multiple_of(4), 0);
        header.extend([0; 6]);
        header.extend(language.to_le_bytes());
        header.extend([0; 8]);
        file.extend((data.len() as u32).to_le_bytes());
        file.extend((header.len() as u32 + 8).to_le_bytes());
        file.extend(header);
        file.extend(data);
        file.resize(file.len().next_multiple_of(4), 0);
    };
    entry(&[0xFF, 0xFF, 0, 0], 0, 0, &[]);
    let mut kind = utf16("TYPELIB");
    kind.extend([0, 0]);
    entry(&kind, id, language, b"mine");
    file
}

#[test]
fn a_resource_in_the_place_of_the_type_library_is_refused() {
    let project = format!("{PROJECT}ResFile32=\"r.res\"\r\n");
    let class = class("Class1", "True", "True");
    for (test, id, language, taken) in [
        ("dll_resource_taken", 1, 0, true),
        ("dll_resource_other_id", 2, 0, false),
        ("dll_resource_other_language", 1, 0x409, false),
    ] {
        let folder = folder(test, &project, &[("Class1.cls", &class)]);
        std::fs::write(folder.input("r.res").project_path, resource_file(id, language)).unwrap();
        let result = build(&folder.input("p.vbp"));
        match result {
            Err(BuildError::Unsupported { part, .. }) if taken => {
                assert_eq!(part, Unsupported::ServerTypeLibraryResource)
            }
            Ok(_) if !taken => {}
            other => panic!("{test}: {other:?}"),
        }
    }
}

#[test]
fn other_kinds_of_project_still_hold_no_public_class() {
    let class = class("Class1", "True", "True");
    let module = "Attribute VB_Name = \"Module1\"\r\nSub Main()\r\nEnd Sub\r\n";
    for (test, kind) in [("exe_public", "Exe"), ("server_exe_public", "OleExe")] {
        let project = format!(
            "Type={kind}\r\nClass=Class1; Class1.cls\r\nModule=Module1; Module1.bas\r\n\
             Startup=\"Sub Main\"\r\nName=\"Project1\"\r\nCompilationType=-1\r\n"
        );
        let error = failure(test, &project, &[("Class1.cls", &class), ("Module1.bas", module)]);
        let expected = CompileUnsupported::ClassAttribute {
            module: "Class1".to_owned(),
            attribute: "VB_Exposed".to_owned(),
        };
        assert!(
            matches!(&error, BuildError::Compile(CompileError::Unsupported(part)) if *part == expected),
            "{test}: {error:?}"
        );
    }
}

fn procedure(
    name: &str,
    kind: ProcedureKind,
    visibility: Visibility,
    params: Vec<Parameter>,
) -> ProcedureDeclaration {
    ProcedureDeclaration {
        name: name.to_owned(),
        kind,
        visibility,
        params,
        attributes: Attributes::default(),
    }
}

fn parameter(name: &str, automation: u16, passing: Passing) -> Parameter {
    Parameter {
        name: name.to_owned(),
        ty: TypeDesc::Simple(automation),
        passing,
        optional: false,
        default: None,
        param_array: false,
    }
}

/// Builds the DLL of one public class holding `body` and finds its library, registration and
/// the names of its members in it.
fn assert_built(test: &str, body: &str, library: &[u8], names: &[&str]) {
    let text = class("Class1", "True", "True") + body;
    let folder = folder(test, PROJECT, &[("Class1.cls", &text)]);
    let file = std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap();
    let image = Image::read(&file);
    let resources = image.resources();
    let libraries = resources.iter().filter(|(_, _, data)| data == library).count();
    assert_eq!(libraries, 1, "{test}");
    assert_eq!(occurrences(&file, &registration()), 1, "{test}");
    let code = image.sections.iter().find(|section| section.name == ".text").unwrap();
    for name in names {
        let mut held = name.as_bytes().to_vec();
        held.push(0);
        assert!(occurrences(&code.data, &held) >= 1, "{test}: {name}");
    }
}

#[test]
fn a_public_sub_is_in_the_library_of_a_public_class() {
    let library = library_with(
        &[],
        &[procedure("Plain", ProcedureKind::Sub, Visibility::Public, vec![])],
    );
    assert_ne!(library, library_of(&[]));
    assert_built("dll_sub", "Public Sub Plain()\r\nEnd Sub\r\n", &library, &["Plain"]);
}

#[test]
fn the_procedures_of_a_public_class_are_in_its_library() {
    let body = "Public Total As Long\r\n\
        Private Sub Hidden(x As Long)\r\nEnd Sub\r\n\
        Public Sub Take(ByVal a1 As Integer, s1 As String, ByVal o1 As Object)\r\nEnd Sub\r\n\
        Public Function Twice(ByVal n1 As Long) As Long\r\n    Twice = n1 + n1\r\nEnd Function\r\n\
        Public Property Get Size() As Long\r\n    Size = Total\r\nEnd Property\r\n\
        Public Property Let Size(ByVal n2 As Long)\r\n    Total = n2\r\nEnd Property\r\n\
        Public Property Set Owner(o2 As Object)\r\nEnd Property\r\n\
        Private Sub Class_Initialize()\r\n    Total = 1\r\nEnd Sub\r\n\
        Private Sub Class_Terminate()\r\nEnd Sub\r\n";
    let long = TypeDesc::Simple(3);
    let public = Visibility::Public;
    let library = library_with(
        &[variable("Total", public, long.clone())],
        &[
            procedure(
                "Hidden",
                ProcedureKind::Sub,
                Visibility::Private,
                vec![parameter("x", 3, Passing::ByRef)],
            ),
            procedure(
                "Take",
                ProcedureKind::Sub,
                public,
                vec![
                    parameter("a1", 2, Passing::ByVal),
                    parameter("s1", 8, Passing::ByRef),
                    parameter("o1", 9, Passing::ByVal),
                ],
            ),
            procedure(
                "Twice",
                ProcedureKind::Function(long.clone()),
                public,
                vec![parameter("n1", 3, Passing::ByVal)],
            ),
            procedure("Size", ProcedureKind::PropertyGet(long), public, vec![]),
            procedure(
                "Size",
                ProcedureKind::PropertyLet,
                public,
                vec![parameter("n2", 3, Passing::ByVal)],
            ),
            procedure(
                "Owner",
                ProcedureKind::PropertySet,
                public,
                vec![parameter("o2", 9, Passing::ByRef)],
            ),
            procedure("Class_Initialize", ProcedureKind::Sub, Visibility::Private, vec![]),
            procedure("Class_Terminate", ProcedureKind::Sub, Visibility::Private, vec![]),
        ],
    );
    assert_built("dll_procedures", body, &library, &["Total", "Take", "Twice", "Size", "Owner"]);
}

#[test]
fn a_name_of_a_public_procedure_that_would_be_spelled_otherwise_is_refused() {
    for (test, body, name) in [
        (
            "dll_spelling_procedure",
            "Public Sub walk()\r\nEnd Sub\r\nPublic Sub Other()\r\n    WALK\r\nEnd Sub\r\n",
            "walk",
        ),
        (
            "dll_spelling_parameter",
            "Public Sub Take(Item As Long)\r\nEnd Sub\r\nPublic Sub Other(item As Long)\r\nEnd Sub\r\n",
            "item",
        ),
        (
            "dll_spelling_after_string",
            "Public Sub Go(n1 As Long)\r\n    Dim s As String\r\n    s = \"'\": N1 = 1\r\nEnd Sub\r\n",
            "n1",
        ),
    ] {
        let text = class("Class1", "True", "True") + body;
        match failure(test, PROJECT, &[("Class1.cls", &text)]) {
            BuildError::Unsupported { part, name: found } => {
                assert_eq!(part, Unsupported::ServerNameSpelling, "{test}");
                assert!(found.eq_ignore_ascii_case(name), "{test}: {found}");
            }
            other => panic!("{test}: {other:?}"),
        }
    }
}

#[test]
fn a_procedure_a_class_cannot_yet_have_is_refused_in_a_public_one() {
    for (test, body) in [
        ("dll_optional", "Public Sub Go(Optional a As Byte = 1)\r\nEnd Sub\r\n"),
        ("dll_friend", "Friend Sub Go()\r\nEnd Sub\r\n"),
        ("dll_static", "Public Static Sub Go()\r\nEnd Sub\r\n"),
    ] {
        let text = class("Class1", "True", "True") + body;
        let error = failure(test, PROJECT, &[("Class1.cls", &text)]);
        assert!(
            matches!(
                &error,
                BuildError::Compile(CompileError::Unsupported(
                    CompileUnsupported::ClassMember { module }
                )) if module == "Class1"
            ),
            "{test}: {error:?}"
        );
    }
}

#[test]
fn enums_and_the_class_itself_are_types_of_the_library() {
    let text = class("Class1", "True", "True")
        + "Public Enum Colour\r\n    Red\r\n    Green = 5\r\nEnd Enum\r\n\
           Private Enum Hidden\r\n    Off\r\nEnd Enum\r\n\
           Public Tint As Colour\r\n\
           Public Following As Class1\r\n\
           Private state As Hidden\r\n\
           Public Function Mix(ByVal other As Colour, peer As Class1) As Class1\r\n\
           End Function\r\n";
    let folder = folder("dll_enums", PROJECT, &[("Class1.cls", &text)]);
    let file = std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap();

    let colour = || TypeDesc::Named(NamedType::Enum("Colour".to_owned()));
    let own = || TypeDesc::Named(NamedType::Class("Class1".to_owned()));
    let parameter = |name: &str, ty, passing| Parameter {
        name: name.to_owned(),
        ty,
        passing,
        optional: false,
        default: None,
        param_array: false,
    };
    let variables = [
        variable("Tint", Visibility::Public, colour()),
        variable("Following", Visibility::Public, own()),
        variable("state", Visibility::Private, TypeDesc::Simple(3)),
    ];
    let procedures = [ProcedureDeclaration {
        name: "Mix".to_owned(),
        kind: ProcedureKind::Function(own()),
        visibility: Visibility::Public,
        params: vec![
            parameter("other", colour(), Passing::ByVal),
            parameter("peer", own(), Passing::ByRef),
        ],
        attributes: Attributes::default(),
    }];
    let types = [UserType {
        name: "Colour".to_owned(),
        id: None,
        body: UserTypeBody::Enum(vec![("Red".to_owned(), 0), ("Green".to_owned(), 5)]),
    }];
    let library = library_declaring(&variables, &procedures, &types);
    let resources = Image::read(&file).resources();
    let libraries = resources.iter().filter(|(_, _, data)| *data == library).count();
    assert_eq!(libraries, 1);
}

#[test]
fn a_public_type_or_a_private_enum_in_what_is_public_is_refused() {
    for (test, body) in [
        ("dll_public_type", "Public Type Pair\r\n    a As Long\r\nEnd Type\r\n"),
        (
            "dll_private_enum",
            "Private Enum E\r\n    A\r\nEnd Enum\r\nPublic Sub Go(x As E)\r\nEnd Sub\r\n",
        ),
    ] {
        let text = class("Class1", "True", "True") + body;
        let folder = folder(test, PROJECT, &[("Class1.cls", &text)]);
        let error = build(&folder.input("p.vbp")).unwrap_err();
        let module = "Class1".to_owned();
        let expected = CompileUnsupported::ClassMember { module };
        assert!(
            matches!(&error, BuildError::Compile(CompileError::Unsupported(part)) if *part == expected),
            "{test}: {error:?}"
        );
    }
}
