//! Project descriptions and the calls every library starts with.

use vb6_typelib::write::*;

pub fn guid(n: u128) -> Guid {
    Guid::from_u128(n)
}

pub fn tool_data() -> Guid {
    Guid::from_u128(0x50867b00_bb69_11d0_a8ff_00a0c9110059)
}

pub fn settings(instancing: Instancing) -> ClassSettings {
    ClassSettings {
        instancing,
        persistable: false,
        data_binding: DataBinding::None,
        data_source: false,
        transaction: None,
    }
}

pub fn class_kind(instancing: Instancing) -> ModuleKind {
    ModuleKind::Class(settings(instancing))
}

pub fn class(name: &str) -> Class {
    Class {
        name: name.into(),
        kind: class_kind(Instancing::MultiUse),
        doc_string: None,
        help_context: 0,
        version: (1, 0),
        class_id: guid(0x100),
        interface_id: guid(0x200),
        compatibility: None,
        repeat_base_members: false,
        bases: vec![],
        variables: vec![],
        with_events_variables: vec![],
        procedures: vec![],
        events: None,
        implements: vec![],
        types: vec![],
    }
}

pub fn project(classes: Vec<Class>) -> Project {
    Project {
        name: "Lib".into(),
        doc_string: None,
        help_context: 0,
        help_file: None,
        version: (2, 1),
        library_id: guid(0x11),
        library_flags: 0,
        control_project: false,
        single_position_per_class: false,
        classes,
    }
}

pub fn element(ty: ProjectType, flags: u16) -> Element<NamedType> {
    Element {
        ty,
        flags,
        default: None,
    }
}

#[allow(dead_code)]
pub fn param_in(ty: ProjectType) -> Element<NamedType> {
    element(ty, 1)
}

pub fn member(
    name: &str,
    id: i32,
    invoke: InvokeKind,
    params: Vec<(&str, Element<NamedType>)>,
) -> Member {
    Member {
        name: name.into(),
        id,
        kind: FunctionKind::Virtual,
        invoke,
        calling_convention: 4,
        params: params
            .into_iter()
            .map(|(n, e)| (n.to_string(), e))
            .collect(),
        optional_params: 0,
        vtable_offset: 28,
        result: element(TypeDesc::Simple(25), 0),
        flags: 0,
        doc_string: None,
        help_context: 0,
    }
}

pub fn variable(name: &str, ty: ProjectType) -> PublicVariable {
    let result = element(TypeDesc::Pointer(Box::new(ty)), 0xa);
    PublicVariable {
        getter: member(
            name,
            0x40030000,
            InvokeKind::PropertyGet,
            vec![("", result)],
        ),
    }
}

pub fn enum_type(name: &str, members: &[(&str, i32)]) -> UserType {
    let members = members.iter().map(|(n, v)| (n.to_string(), *v)).collect();
    UserType {
        name: name.into(),
        id: None,
        body: UserTypeBody::Enum(members),
    }
}

pub fn record_type(name: &str, fields: Vec<(&str, ProjectType)>) -> UserType {
    let fields = fields
        .into_iter()
        .map(|(n, t)| (n.to_string(), t))
        .collect();
    UserType {
        name: name.into(),
        id: None,
        body: UserTypeBody::Record(fields),
    }
}

pub fn imported_type(kind: ImportedKind) -> ImportedType {
    ImportedType {
        library: guid(0x500),
        major: 1,
        minor: 0,
        lcid: 0,
        file: "o.tlb".into(),
        type_guid: guid(0x501),
        kind,
        shape: Default::default(),
    }
}

pub fn library_head() -> Vec<LibraryCall> {
    vec![
        LibraryCall::SetCustomData(tool_data(), 9782),
        LibraryCall::SetLocale(0),
        LibraryCall::SetName("Lib".into()),
        LibraryCall::SetHelpContext(0),
        LibraryCall::SetVersion(2, 1),
        LibraryCall::SetGuid(guid(0x11)),
        LibraryCall::SetLibraryFlags(0),
    ]
}

fn on(index: usize, calls: Vec<TypeCall>) -> Vec<LibraryCall> {
    calls
        .into_iter()
        .map(|call| LibraryCall::Type { index, call })
        .collect()
}

/// The calls that create the two types of a class without settings, the first being `index`.
pub fn class_head(name: &str, index: usize) -> Vec<LibraryCall> {
    let mut calls = vec![
        LibraryCall::CreateType {
            name: format!("_{name}"),
            kind: Kind::Interface,
        },
        LibraryCall::CreateType {
            name: name.into(),
            kind: Kind::CoClass,
        },
    ];
    calls.extend(on(
        index + 1,
        vec![
            TypeCall::SetGuid(guid(0x100)),
            TypeCall::SetVersion(1, 0),
            TypeCall::SetTypeFlags(2),
            TypeCall::SetHelpContext(0),
        ],
    ));
    calls.extend(on(
        index,
        vec![
            TypeCall::SetTypeFlags(0x1d0),
            TypeCall::SetGuid(guid(0x200)),
            TypeCall::SetHelpContext(0),
            TypeCall::SetVersion(1, 0),
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ],
    ));
    calls
}

/// The calls that fill a class without members.
pub fn class_body(index: usize) -> Vec<LibraryCall> {
    let mut calls = on(index, vec![TypeCall::LayOut]);
    calls.extend(on(
        index + 1,
        vec![
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Local(index),
            },
            TypeCall::SetImplementedTypeFlags { index: 0, flags: 1 },
            TypeCall::LayOut,
        ],
    ));
    calls
}

/// The operations on type `ty`.
pub fn on_type(calls: &[LibraryCall], ty: usize) -> Vec<TypeCall> {
    calls
        .iter()
        .filter_map(|c| match c {
            LibraryCall::Type { index, call } if *index == ty => Some(call.clone()),
            _ => None,
        })
        .collect()
}

#[allow(dead_code)]
fn put(out: &mut Vec<u8>, values: &[u32]) {
    values.iter().for_each(|v| out.extend(v.to_le_bytes()));
}

#[allow(dead_code)]
/// A PE image with one section, `.rsrc`, holding the resources (type name, data), each
/// numbered 1 in the neutral language.
pub fn image(resources: &[(&str, Vec<u8>)]) -> Vec<u8> {
    const RVA: u32 = 0x1000;
    const RAW: usize = 0x200;
    let count = resources.len();
    // Directories: the root, then for each type its names and languages, then its data entry.
    let root_size = 16 + 8 * count;
    let per_type = 24 + 24 + 16;
    let names_at = root_size + per_type * count;
    let mut names = Vec::new();
    let mut name_offsets = Vec::new();
    for (name, _) in resources {
        name_offsets.push(names_at + names.len());
        names.extend((name.encode_utf16().count() as u16).to_le_bytes());
        name.encode_utf16().for_each(|c| names.extend(c.to_le_bytes()));
    }
    let mut data_at = (names_at + names.len() + 3) & !3;
    let directory = |out: &mut Vec<u8>, named: u16, numbered: u16| {
        put(out, &[0, 0, 0]);
        out.extend(named.to_le_bytes());
        out.extend(numbered.to_le_bytes());
    };
    let mut section = Vec::new();
    directory(&mut section, count as u16, 0);
    for (index, offset) in name_offsets.iter().enumerate() {
        put(&mut section, &[*offset as u32 | 0x8000_0000, (root_size + per_type * index) as u32 | 0x8000_0000]);
    }
    let mut blobs = Vec::new();
    for (index, (_, data)) in resources.iter().enumerate() {
        let at = root_size + per_type * index;
        directory(&mut section, 0, 1);
        put(&mut section, &[1, (at + 24) as u32 | 0x8000_0000]);
        directory(&mut section, 0, 1);
        put(&mut section, &[0, (at + 48) as u32]);
        put(&mut section, &[RVA + data_at as u32, data.len() as u32, 0, 0]);
        blobs.push((data_at, data));
        data_at = (data_at + data.len() + 3) & !3;
    }
    section.extend(names);
    for (at, data) in blobs {
        section.resize(at, 0);
        section.extend(data.iter());
    }

    let mut file = vec![0; RAW];
    file[..2].copy_from_slice(b"MZ");
    file[0x3C] = 0x40;
    file[0x40..0x44].copy_from_slice(b"PE\0\0");
    file[0x46] = 1; // one section
    file[0x54] = 224; // size of the optional header
    let optional = 0x58;
    file[optional..optional + 2].copy_from_slice(&0x10bu16.to_le_bytes());
    file[optional + 112..optional + 116].copy_from_slice(&RVA.to_le_bytes());
    let header = optional + 224;
    file[header..header + 5].copy_from_slice(b".rsrc");
    for (at, value) in [(8, section.len()), (12, RVA as usize), (16, section.len()), (20, RAW)] {
        file[header + at..header + at + 4].copy_from_slice(&(value as u32).to_le_bytes());
    }
    file.extend(section);
    file
}
