use std::path::PathBuf;

use vb6_formats::vbp::ProjectType;
use vb6_link::{export_file, import_library, Input, LinkOptions, Subsystem, Version};
use vb6_object::{Anchor, ObjectBuilder, SectionFlags};

use super::{link_program, OutputFile};
use crate::options::BuildOptions;

const TIME: u32 = 0x1234_5678;

/// An object file whose start is a return, exporting the start under `exports`.
fn object(exports: &[&str]) -> Vec<u8> {
    let mut object = ObjectBuilder::new(b"MSVBVM60.DLL");
    let section = object.add_section(SectionFlags(0x31));
    object.set_data(section, &[0xC3, 0, 0, 0]).unwrap();
    let start = Anchor { section, offset: 0 };
    object.set_entry(start);
    for name in exports {
        object.export(name.as_bytes(), start).unwrap();
    }
    object.write(b"a.obj", TIME).unwrap()
}

fn options(output: PathBuf) -> BuildOptions {
    BuildOptions {
        flags: 0,
        image_version: (2, 3),
        subsystem_version: (4, 0),
        base_address: 0x1100_0000,
        runtime_library: "",
        output,
        product_directory: PathBuf::new(),
        c2_switches: None,
        link_switches: None,
        type_library: None,
        native_library: None,
    }
}

fn link_options(output_name: &str, dll: bool) -> LinkOptions {
    LinkOptions {
        entry: "__vbaS".to_owned(),
        output_name: output_name.to_owned(),
        base_address: 0x1100_0000,
        subsystem: Subsystem::Windows,
        subsystem_version: Version { major: 4, minor: 0 },
        version: Version { major: 2, minor: 3 },
        dll,
        debug_info: false,
        remove_unreferenced: true,
        merges: vec![(".rdata".to_owned(), ".text".to_owned())],
        timestamp: TIME,
    }
}

fn inputs(object: &[u8]) -> [Input; 1] {
    [Input { name: "a.obj".to_owned(), data: object.to_vec() }]
}

fn link(kind: ProjectType, output: &str, object: &[u8]) -> Vec<OutputFile> {
    let output = PathBuf::from("out").join(output);
    link_program(kind, &options(output), "a.obj".to_owned(), object.to_vec(), TIME).unwrap()
}

#[test]
fn a_library_comes_with_its_import_library_and_export_file() {
    for (output, base) in [("Server.dll", "Server"), ("My.Server.dll", "My.Server"), ("Server", "Server")] {
        let object = object(&["DllCanUnloadNow", "DllMain"]);
        let expected = link_options(output, true);
        let directory = PathBuf::from("out");
        let files = vec![
            OutputFile {
                path: directory.join(format!("{base}.lib")),
                data: import_library(&expected, &inputs(&object)).unwrap().unwrap(),
            },
            OutputFile {
                path: directory.join(format!("{base}.exp")),
                data: export_file(&expected, &inputs(&object)).unwrap().unwrap(),
            },
            OutputFile {
                path: directory.join(output),
                data: vb6_link::link(&expected, &inputs(&object)).unwrap(),
            },
        ];
        assert_eq!(link(ProjectType::OleDll, output, &object), files, "{output}");
    }
}

#[test]
fn a_program_that_exports_nothing_is_written_alone() {
    let object = object(&[]);
    for (kind, output, dll) in [(ProjectType::Exe, "p.exe", false), (ProjectType::OleDll, "p.dll", true)] {
        let data = vb6_link::link(&link_options(output, dll), &inputs(&object)).unwrap();
        let file = OutputFile { path: PathBuf::from("out").join(output), data };
        assert_eq!(link(kind, output, &object), [file], "{output}");
    }
}
