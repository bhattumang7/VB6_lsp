//! Inputs shared by the program tests.

#![allow(dead_code)]

use vb6_formats::vbp::ProjectType;
use vb6_make::program::*;
use vb6_make::project_file::ProjectText;
use vb6_make::settings::{Edition, ProjectSettings};
use vb6_object::{ObjectBuilder, SectionFlags, SectionId};

pub fn words(values: &[u32]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

pub fn shorts(values: &[u16]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

pub fn join(parts: &[&[u8]]) -> Vec<u8> {
    parts.concat()
}

/// Settings of a project file with the given lines.
pub fn settings(kind: ProjectType, lines: &str) -> ProjectSettings {
    let text = ProjectText::parse(lines).unwrap();
    ProjectSettings::read(kind, &text, Edition::Enterprise)
}

pub fn sections<const N: usize>() -> [SectionId; N] {
    let mut builder = ObjectBuilder::new(b"MSVBVM60.DLL");
    std::array::from_fn(|_| builder.add_section(SectionFlags(0)))
}

pub fn language() -> Language {
    Language {
        library: b"VB6.DLL".to_vec(),
        id: 0x409,
        secondary_library: b"VB6XX.DLL".to_vec(),
        secondary_id: 0x407,
        registry_override: None,
        override_id: 0x40C,
    }
}

pub fn names() -> Names {
    Names {
        base_name: b"app".to_vec(),
        title: b"My App".to_vec(),
        help_file: b"a.hlp".to_vec(),
        project_name: b"Project1".to_vec(),
    }
}

pub fn guid(first: u8) -> Guid {
    std::array::from_fn(|i| first + i as u8)
}

pub fn module(kind: ModuleKind) -> DesignedModule {
    DesignedModule {
        object_id: guid(0x10),
        instance_value: 0x0102_0304,
        runtime_byte: 0,
        flag_5: false,
        startup: false,
        form_data: vec![0xAA; 5],
        kind,
    }
}

pub fn control() -> UserControl {
    UserControl {
        class_id: guid(0x40),
        designer_value: 0x1122_3344,
        public: None,
        flag_15: false,
        flag_16: false,
        extension: Vec::new(),
    }
}

pub fn class(origin: ClassOrigin) -> ComponentClass {
    ComponentClass {
        used: true,
        has_runtime_record: true,
        origin,
        class_id: guid(0x01),
        identifiers: [guid(0x11), guid(0x21), guid(0x31), guid(0x41), guid(0x61), guid(0x71)],
        values: [0x50, 0x54, 0x58, 0x5C],
        flags: [0x84, 0x88],
        status: 0x100,
        status_2: 0x8E,
        events: None,
        blocks: [None, None, None, None],
        qualified_name: b"Lib.Ctl".to_vec(),
        short_name: b"Ctl".to_vec(),
    }
}

pub fn referenced(licensing: Licensing, data_source: Option<DataSource>) -> ClassOrigin {
    ClassOrigin::Referenced { server_file: b"lib.ocx".to_vec(), licensing, data_source }
}
