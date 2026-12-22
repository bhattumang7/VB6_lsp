//! A project on disk to a finished program.

mod build_support;

use build_support::*;
use vb6_make::build::build;

const PCODE: &str = "Type=Exe\r\nModule=Module1; Module1.bas\r\nStartup=\"Sub Main\"\r\nCompilationType=-1\r\n";
const MODULE: &str = "Attribute VB_Name = \"Module1\"
Sub Main()
    Dim n As Long
    n = 5
End Sub
";

#[test]
fn first_program() {
    let folder = Folder::new("first_program");
    folder.write(
        "Project1.vbp",
        "Type=Exe\r\nModule=Module1; Module1.bas\r\nStartup=\"Sub Main\"\r\nName=\"Project1\"\r\n\
         CompilationType=-1\r\nMajorVer=2\r\nMinorVer=3\r\n",
    );
    folder.write("Module1.bas", MODULE);
    let output = build(&folder.input("Project1.vbp")).unwrap();
    assert_eq!(output, folder.path.join("Project1.exe"));
    let image = Image::read(&std::fs::read(&output).unwrap());

    assert_eq!(image.machine, 0x14C);
    assert_eq!(image.time, 0x1234_5678);
    assert_eq!(image.base, 0x40_0000);
    assert_eq!(image.image_version, (2, 3));
    assert_eq!(image.subsystem_version, (4, 0));
    assert_eq!(image.subsystem, 2);
    assert_eq!(image.characteristics & 0x2000, 0, "not a library");
    let names: Vec<&str> = image.sections.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(names, [".text", ".data", ".rsrc"]);

    // The runtime is imported by ordinal 100 for the start of the program.
    let imports = image.imports();
    let [(library, functions)] = imports.as_slice() else { panic!("{imports:?}") };
    assert_eq!(library, "MSVBVM60.DLL");
    assert_eq!(
        functions.iter().map(|f| f.0.as_str()).collect::<Vec<_>>(),
        ["__vbaExceptHandler", "ProcCallEngine", "#100"]
    );

    // Start: push the header's address, call the runtime's thunk.
    let entry = image.entry;
    let code = image.at(entry, 10);
    assert_eq!(code[0], 0x68);
    assert_eq!(code[5], 0xE8);
    let header = dword(code, 1);
    let thunk = (entry + 10).wrapping_add(dword(code, 6));
    assert_eq!(image.at(thunk, 2), [0xFF, 0x25]);
    assert_eq!(image.dword(thunk + 2), functions[2].1);

    let record = image.at(header, 0x78);
    assert_eq!(&record[..6], b"VB5!\x36\x26");
    assert_eq!(&record[6..0x14], b"VB6ENU.DLL\0\0\0\0");
    assert_eq!(&record[0x14..0x22], b"*\0\0\0\0\0\0\0\0\0\0\0\0\0");
    assert_eq!(word(record, 0x22), 10);
    assert_eq!((dword(record, 0x24), dword(record, 0x28)), (0x409, 0x409));
    assert_eq!(dword(record, 0x34), 0x0030_F000);
    assert_eq!(dword(record, 0x38), 0xFFFF_FF00);
    assert_eq!(dword(record, 0x3C), 8, "single threaded");
    assert_eq!(dword(record, 0x40), 1);
    assert_eq!(&record[0x44..0x4C], [0; 8], "no designed modules, components or slots");

    // Sub Main's stub: the procedure's descriptor, then the engine.
    let stub = image.at(dword(record, 0x2C), 12);
    assert_eq!((stub[0], stub[5], &stub[10..]), (0xBA, 0xB9, &[0xFF, 0xE1][..]));
    let descriptor = dword(stub, 1);
    let object_information = image.dword(descriptor);
    assert_eq!(image.at(object_information, 4), [1, 0, 0, 0]);
    // The engine is the second thunk, ProcCallEngine.
    assert_eq!(image.dword(dword(stub, 6) + 2), functions[1].1);

    // The project information starts the root record section; it leads to the object table.
    let project = dword(record, 0x30);
    assert_eq!(image.at(project, 4), [0xF4, 1, 0, 0]);
    let object_table = image.dword(project + 4);
    assert_eq!(image.dword(object_information + 4), object_table);

    // The root record: its version, the object table, the code's bounds, the address
    // of the uninitialised data, the exception handler and
    // the (empty) external table; every other byte is zero. The size of the
    // uninitialised data (offset 0x14) is not looked at here.
    let root = image.at(project, 0x23C);
    for (at, word) in root.chunks(4).enumerate().filter(|(at, _)| at * 4 != 0x14) {
        let filled = matches!(at * 4, 0x00 | 0x04 | 0x0C | 0x10 | 0x18 | 0x1C | 0x234);
        assert_eq!(word != [0; 4], filled, "root record offset {:#x}", at * 4);
    }
    let data = image.sections.iter().find(|s| s.name == ".data").unwrap();
    let uninitialized = dword(root, 0x18) - image.base;
    assert!(uninitialized >= data.address && uninitialized < data.address + data.size);
    // The object table: an identifier that could not be made is all zero and
    // still flagged; no project option. The first locale is always US English.
    assert_eq!(image.at(object_table + 0x18, 0x10), [0; 0x10]);
    assert_eq!(image.at(object_table + 0x28, 2), [8, 0]);
    assert_eq!((image.dword(object_table + 0x44), image.dword(object_table + 0x48)), (0x409, 0x409));

    // No designed modules or components: both tables are empty, as is the registration.
    for field in [0x4C, 0x50, 0x54] {
        assert!(image.contains(dword(record, field)), "header field {field:#x}");
    }
    let strings: Vec<&[u8]> = (0..4)
        .map(|i| {
            let start = header + dword(record, 0x58 + 4 * i);
            let text = image.at(start, 16);
            &text[..text.iter().position(|&b| b == 0).unwrap()]
        })
        .collect();
    assert_eq!(strings, [&b"Project1"[..], b"Project1", b"", b"Project1"]);

    let resources = image.resources();
    let ids: Vec<(u32, u32)> = resources.iter().map(|r| (r.0, r.1)).collect();
    // The application icon, its group, and the version.
    assert_eq!(ids, [(3, 30001), (14, 1), (16, 1)]);
    assert_eq!(resources[0].2, ICON_IMAGE);
    assert_eq!(&resources[2].2[6..38], utf16("VS_VERSION_INFO\0"));
}

#[test]
fn the_builds_identifier_and_the_environments_language() {
    let folder = Folder::new("identifier_and_language");
    folder.write("Project1.vbp", "Type=Exe\r\nModule=Module1; Module1.bas\r\nStartup=\"Sub Main\"\r\n\
         CompilationType=-1\r\n");
    folder.write("Module1.bas", MODULE);
    let mut input = folder.input("Project1.vbp");
    input.project_id = Some(*b"0123456789abcdef");
    input.environment_language = 0x407;
    let image = Image::read(&std::fs::read(build(&input).unwrap()).unwrap());

    let header = dword(image.at(image.entry, 5), 1);
    let record = image.at(header, 0x78);
    assert_eq!((dword(record, 0x24), dword(record, 0x28)), (0x409, 0x409));

    // The object table holds the identifier and the flag saying that it has one.
    let object_table = image.dword(dword(record, 0x30) + 4);
    assert_eq!(image.at(object_table + 0x18, 0x12), b"0123456789abcdef\x08\0");

    let resources = image.resources();
    let version = &resources.last().unwrap().2;
    let translation = [utf16("Translation\0"), vec![0, 0, 0x07, 0x04, 0xB0, 0x04]].concat();
    assert!(version.windows(translation.len()).any(|w| w == translation));
    let table = utf16("040704B0\0");
    assert!(version.windows(table.len()).any(|w| w == table));
}

#[test]
fn the_users_locale_is_only_the_second_of_the_tables_two() {
    let folder = Folder::new("locales");
    folder.write("p.vbp", PCODE);
    folder.write("Module1.bas", MODULE);
    let mut input = folder.input("p.vbp");
    input.lcid = 0x407;
    let image = Image::read(&std::fs::read(build(&input).unwrap()).unwrap());
    let header = dword(image.at(image.entry, 5), 1);
    let object_table = image.dword(dword(image.at(header, 0x78), 0x30) + 4);
    assert_eq!((image.dword(object_table + 0x44), image.dword(object_table + 0x48)), (0x409, 0x407));
}

#[test]
fn a_required_license_key_is_flagged_in_the_header() {
    let cases = [("", 8), ("RequireLicenseKey=0", 10), ("RequireLicenseKey=1", 10), ("RequireLicenseKey=-1", 10)];
    for (line, flags) in cases {
        let folder = Folder::new("license_key");
        folder.write("p.vbp", &format!("{PCODE}{line}\r\n"));
        folder.write("Module1.bas", MODULE);
        let image = Image::read(&std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap());
        let header = dword(image.at(image.entry, 5), 1);
        assert_eq!(dword(image.at(header, 0x78), 0x3C), flags, "{line:?}");
    }
}

#[test]
fn the_help_context_is_kept_in_the_project_tables() {
    let cases = [("", 0), ("HelpContextID=\"12\"", 12), ("HelpContextID=\" -2x\"", -2i32 as u32)];
    for (line, context) in cases {
        let folder = Folder::new("help_context");
        folder.write("p.vbp", &format!("{PCODE}{line}\r\n"));
        folder.write("Module1.bas", MODULE);
        let image = Image::read(&std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap());
        let header = dword(image.at(image.entry, 5), 1);
        let object_table = image.dword(dword(image.at(header, 0x78), 0x30) + 4);
        let information = image.dword(object_table + 8);
        assert_eq!(image.dword(information + 0x20), u32::MAX, "{line:?}");
        assert_eq!(image.dword(information + 0x24), context, "{line:?}");
    }
}

#[test]
fn an_icon_form_setting_without_forms_leaves_the_program_as_it_is() {
    let images: Vec<_> = ["", "IconForm=\"Gone\"", "DllRestrictions=1"]
        .into_iter()
        .map(|line| {
            let folder = Folder::new("unused_settings");
            folder.write("p.vbp", &format!("{PCODE}{line}\r\n"));
            folder.write("Module1.bas", MODULE);
            std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap()
        })
        .collect();
    assert_eq!(images[1], images[0]);
    assert_eq!(images[2], images[0]);
}

#[test]
fn a_module_with_string_variant_and_object_variables() {
    let folder = Folder::new("variable_types");
    folder.write("p.vbp", PCODE);
    folder.write(
        "Module1.bas",
        "Attribute VB_Name = \"Module1\"\nPrivate s As String\nPublic v As Variant\nSub Main()\n    \
         Dim o As Object\n    Dim t As String\n    t = \"text\"\n    s = t\n    \
         End Sub\n",
    );
    let output = build(&folder.input("p.vbp")).unwrap();
    let image = Image::read(&std::fs::read(&output).unwrap());
    let header = dword(image.at(image.entry, 5), 1);
    assert_eq!(&image.at(header, 6)[..4], b"VB5!");
    let literal = utf16("text\0");
    assert!(image.sections.iter().any(|s| s.data.windows(literal.len()).any(|w| w == literal)));
}

#[test]
fn each_modules_descriptor_counts_its_procedures() {
    let folder = Folder::new("method_counts");
    folder.write(
        "p.vbp",
        "Type=Exe\r\nModule=Module1; Module1.bas\r\nModule=Module2; Module2.bas\r\n\
         Module=Module3; Module3.bas\r\nStartup=\"Sub Main\"\r\nCompilationType=-1\r\n",
    );
    folder.write(
        "Module1.bas",
        "Attribute VB_Name = \"Module1\"\nSub Main()\nEnd Sub\nPrivate Sub Hidden()\nEnd Sub\n\
         Public Sub Shown()\nEnd Sub\n",
    );
    folder.write("Module2.bas", "Attribute VB_Name = \"Module2\"\nPublic n As Long\n");
    folder.write("Module3.bas", "Attribute VB_Name = \"Module3\"\nSub Other()\nEnd Sub\n");
    let image = Image::read(&std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap());
    let header = dword(image.at(image.entry, 5), 1);
    let object_table = image.dword(dword(image.at(header, 0x78), 0x30) + 4);
    let descriptors = image.dword(object_table + 0x30);
    assert_eq!(word(image.at(object_table + 0x2A, 2), 0), 3);
    // The count, and no list of names for a standard module.
    for (index, count) in [(0, 3), (1, 0), (2, 1)] {
        let descriptor = descriptors + 0x30 * index;
        assert_eq!(image.dword(descriptor + 0x1C), count, "module {index}");
        assert_eq!(image.dword(descriptor + 0x20), 0, "module {index}");
    }
}

/// The program header and the registration data of a project of one standard
/// module with `settings` added to its project file.
fn header_and_registration(
    test: &str,
    settings: &str,
    library_id: Option<[u8; 16]>,
    length: usize,
) -> (Vec<u8>, Vec<u8>) {
    let folder = Folder::new(test);
    folder.write("p.vbp", &format!("{PCODE}Name=\"Project1\"\r\n{settings}"));
    folder.write("Module1.bas", MODULE);
    let mut input = folder.input("p.vbp");
    input.library_id = library_id;
    let image = Image::read(&std::fs::read(build(&input).unwrap()).unwrap());
    let header_address = dword(image.at(image.entry, 5), 1);
    // The header, then room for its strings.
    let header = image.at(header_address, 0x78 + 0x140).to_vec();
    let registration = image.at(dword(&header, 0x54), length).to_vec();
    (header, registration)
}

/// The record of the registration data: the string offsets and the library's
/// identifier, flags and version.
fn registration_record(name: u32, directory: u32, description: u32, id: [u8; 16]) -> Vec<u8> {
    let mut record: Vec<u8> =
        [0, name, directory, description].iter().flat_map(|value| value.to_le_bytes()).collect();
    record.extend(id);
    record.extend([0; 4]);
    // No flags; version 1.0.
    record.extend([0, 0, 1, 0, 0, 0, 0, 0]);
    record
}

#[test]
fn the_registration_data_holds_the_type_library_and_the_projects_texts() {
    let id = *b"LIBRARY-IDENTITY";
    let (_, data) = header_and_registration(
        "registration_texts",
        "Description=\"About it\"\r\nHelpFile=\"C:\\help\\a.hlp\"\r\n",
        Some(id),
        0x58,
    );
    let mut expected = registration_record(0x30, 0x50, 0x40, id);
    expected.resize(0x30, 0);
    expected.extend_from_slice(b"Project1\0\0\0\0\0\0\0\0");
    expected.extend_from_slice(b"About it\0\0\0\0\0\0\0\0");
    expected.extend_from_slice(b"C:\\help\0");
    assert_eq!(data, expected);
}

#[test]
fn an_empty_description_and_no_library_identifier_leave_nothing() {
    let (_, data) = header_and_registration("registration_empty", "Description=\"\"\r\n", None, 0x41);
    let mut expected = registration_record(0x30, 0x40, 0, [0; 16]);
    expected.resize(0x30, 0);
    expected.extend_from_slice(b"Project1\0\0\0\0\0\0\0\0\0");
    assert_eq!(data, expected);
}

#[test]
fn the_header_keeps_259_bytes_of_the_help_file() {
    let path = format!("C:\\d\\{}", "a".repeat(300));
    let (header, data) = header_and_registration(
        "long_help_file",
        &format!("HelpFile=\"{path}\"\r\n"),
        Some([7; 16]),
        0x45,
    );
    let at = dword(&header, 0x60) as usize;
    assert_eq!(&header[at..at + 260], [&path.as_bytes()[..259], &[0]].concat());
    // The project name follows straight after.
    assert_eq!(dword(&header, 0x64) as usize, at + 260);
    let mut expected = registration_record(0x30, 0x40, 0, [7; 16]);
    expected.resize(0x30, 0);
    expected.extend_from_slice(b"Project1\0\0\0\0\0\0\0\0C:\\d\0");
    assert_eq!(data, expected);
}
