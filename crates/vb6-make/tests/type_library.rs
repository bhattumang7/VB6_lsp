use vb6_make::build::{
    add_type_library, plain_class_library, LibraryClass, LibraryProject, PlainLibrary,
    PlainLibraryError,
};
use vb6_object::{ObjectBuilder, ObjectError};
use vb6_typelib::write::{
    build_library, member_signatures, write_msft, Attributes, Class, ClassSettings, DataBinding,
    Guid, Instancing, InterfaceRecord, Kind, LibraryCall, ModuleKind, Project, TypeCall, TypeDesc,
    TypeRef, VariableDeclaration, Visibility,
};

const PROJECT: LibraryProject = LibraryProject {
    name: "Lib",
    library_id: [0x11; 16],
    description: None,
    help_file: None,
    help_context: 0,
};

const TOOL_DATA: Guid = Guid([
    0, 0x7b, 0x86, 0x50, 0x69, 0xbb, 0xd0, 0x11, 0xa8, 0xff, 0x00, 0xa0, 0xc9, 0x11, 0x00, 0x59,
]);

/// A class with nothing to say of itself.
fn thing() -> LibraryClass<'static> {
    LibraryClass {
        name: "Thing",
        class_id: [0x22; 16],
        description: None,
        help_context: 0,
        variables: &[],
        procedures: &[],
        types: &[],
    }
}

fn build(
    project: &LibraryProject,
    classes: &[LibraryClass],
) -> Result<PlainLibrary, PlainLibraryError> {
    let mut next = 0u128;
    plain_class_library(project, classes, encoding_rs::WINDOWS_1252, &mut || {
        next += 1;
        Guid::from_u128(next)
    })
}

fn class(name: &str, class_id: u8, interface_id: u128) -> Class {
    Class {
        name: name.to_owned(),
        kind: ModuleKind::Class(ClassSettings {
            instancing: Instancing::MultiUse,
            persistable: false,
            data_binding: DataBinding::None,
            data_source: false,
            transaction: None,
        }),
        doc_string: None,
        help_context: 0,
        version: (1, 0),
        class_id: Guid([class_id; 16]),
        interface_id: Guid::from_u128(interface_id),
        compatibility: None,
        repeat_base_members: false,
        bases: Vec::new(),
        variables: Vec::new(),
        with_events_variables: Vec::new(),
        procedures: Vec::new(),
        events: None,
        implements: Vec::new(),
        types: Vec::new(),
    }
}

#[test]
fn each_plain_class_is_published_under_its_own_identifiers() {
    let classes = [
        LibraryClass {
            name: "Thing",
            class_id: [0x22; 16],
            description: None,
            help_context: 0,
            variables: &[],
            procedures: &[],
            types: &[],
        },
        LibraryClass {
            name: "Other",
            class_id: [0x33; 16],
            description: None,
            help_context: 0,
            variables: &[],
            procedures: &[],
            types: &[],
        },
    ];
    let library = build(&PROJECT, &classes).unwrap();
    assert_eq!(
        library.project,
        Project {
            name: "Lib".to_owned(),
            doc_string: None,
            help_context: 0,
            help_file: None,
            version: (1, 0),
            library_id: Guid([0x11; 16]),
            library_flags: 0,
            control_project: false,
            single_position_per_class: false,
            classes: vec![class("Thing", 0x22, 1), class("Other", 0x33, 2)],
        }
    );
    assert_eq!(
        library.records,
        [
            InterfaceRecord {
                interface_ids: vec![Guid::from_u128(1)],
                source_ids: Vec::new()
            },
            InterfaceRecord {
                interface_ids: vec![Guid::from_u128(2)],
                source_ids: Vec::new()
            },
        ]
    );
}

#[test]
fn the_file_of_a_class_has_a_dual_interface_and_a_creatable_class() {
    let library = build(&PROJECT, &[thing()]).unwrap();
    let on = |index, call| LibraryCall::Type { index, call };
    let calls = vec![
        LibraryCall::SetCustomData(TOOL_DATA, 9782),
        LibraryCall::SetLocale(0),
        LibraryCall::SetName("Lib".to_owned()),
        LibraryCall::SetHelpContext(0),
        LibraryCall::SetVersion(1, 0),
        LibraryCall::SetGuid(Guid([0x11; 16])),
        LibraryCall::SetLibraryFlags(0),
        LibraryCall::CreateType {
            name: "_Thing".to_owned(),
            kind: Kind::Interface,
        },
        LibraryCall::CreateType {
            name: "Thing".to_owned(),
            kind: Kind::CoClass,
        },
        on(1, TypeCall::SetGuid(Guid([0x22; 16]))),
        on(1, TypeCall::SetVersion(1, 0)),
        on(1, TypeCall::SetTypeFlags(2)),
        on(1, TypeCall::SetHelpContext(0)),
        on(0, TypeCall::SetTypeFlags(0x1d0)),
        on(0, TypeCall::SetGuid(Guid::from_u128(1))),
        on(0, TypeCall::SetHelpContext(0)),
        on(0, TypeCall::SetVersion(1, 0)),
        on(
            0,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ),
        on(0, TypeCall::LayOut),
        on(
            1,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Local(0),
            },
        ),
        on(1, TypeCall::SetImplementedTypeFlags { index: 0, flags: 1 }),
        on(1, TypeCall::LayOut),
        LibraryCall::Save,
    ];
    assert_eq!(
        library.file,
        write_msft(&calls, encoding_rs::WINDOWS_1252).unwrap()
    );
    assert_eq!(&library.file[..4], b"MSFT");
}

#[test]
fn a_project_without_classes_has_no_library() {
    assert_eq!(
        build(&PROJECT, &[]).unwrap_err(),
        PlainLibraryError::NoClass
    );
}

#[test]
fn what_describes_the_project_and_a_class_is_published() {
    let project = LibraryProject {
        description: Some("About the project"),
        help_file: Some("help\\a.chm"),
        help_context: 5,
        ..PROJECT
    };
    let classes = [LibraryClass {
        description: Some("About the class"),
        help_context: 9,
        ..thing()
    }];
    let library = build(&project, &classes).unwrap();
    let mut described = class("Thing", 0x22, 1);
    described.doc_string = Some("About the class".to_owned());
    described.help_context = 9;
    assert_eq!(
        library.project,
        Project {
            name: "Lib".to_owned(),
            doc_string: Some("About the project".to_owned()),
            help_context: 5,
            help_file: Some("help\\a.chm".to_owned()),
            version: (1, 0),
            library_id: Guid([0x11; 16]),
            library_flags: 0,
            control_project: false,
            single_position_per_class: false,
            classes: vec![described],
        }
    );
    let on = |index, call| LibraryCall::Type { index, call };
    let text = || TypeCall::SetDocString("About the class".to_owned());
    let calls = vec![
        LibraryCall::SetCustomData(TOOL_DATA, 9782),
        LibraryCall::SetLocale(0),
        LibraryCall::SetName("Lib".to_owned()),
        LibraryCall::SetDocString("About the project".to_owned()),
        LibraryCall::SetHelpContext(5),
        LibraryCall::SetHelpFile("help\\a.chm".to_owned()),
        LibraryCall::SetVersion(1, 0),
        LibraryCall::SetGuid(Guid([0x11; 16])),
        LibraryCall::SetLibraryFlags(0),
        LibraryCall::CreateType {
            name: "_Thing".to_owned(),
            kind: Kind::Interface,
        },
        LibraryCall::CreateType {
            name: "Thing".to_owned(),
            kind: Kind::CoClass,
        },
        on(1, TypeCall::SetGuid(Guid([0x22; 16]))),
        on(1, TypeCall::SetVersion(1, 0)),
        on(1, TypeCall::SetTypeFlags(2)),
        on(1, text()),
        on(1, TypeCall::SetHelpContext(9)),
        on(0, TypeCall::SetTypeFlags(0x1d0)),
        on(0, TypeCall::SetGuid(Guid::from_u128(1))),
        on(0, text()),
        on(0, TypeCall::SetHelpContext(9)),
        on(0, TypeCall::SetVersion(1, 0)),
        on(
            0,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ),
        on(0, TypeCall::LayOut),
        on(
            1,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Local(0),
            },
        ),
        on(1, TypeCall::SetImplementedTypeFlags { index: 0, flags: 1 }),
        on(1, TypeCall::LayOut),
        LibraryCall::Save,
    ];
    assert_eq!(
        library.file,
        write_msft(&calls, encoding_rs::WINDOWS_1252).unwrap()
    );
}

#[test]
fn the_library_is_the_type_library_resource() {
    let mut object = ObjectBuilder::default();
    assert_eq!(object.type_library().unwrap(), None);
    add_type_library(&mut object, &[1, 2, 3, 4]).unwrap();
    assert_eq!(object.type_library().unwrap(), Some(vec![1, 2, 3, 4]));
    assert!(matches!(
        add_type_library(&mut object, &[5]),
        Err(ObjectError::DuplicateResource)
    ));
}

#[test]
fn the_public_variables_of_a_class_are_its_members() {
    let variable = |name: &str, visibility, automation| VariableDeclaration {
        name: name.to_owned(),
        visibility,
        ty: TypeDesc::Simple(automation),
        with_events: false,
        attributes: Attributes::default(),
    };
    let variables = [
        variable("a", Visibility::Public, 3),
        variable("b", Visibility::Private, 8),
        variable("c", Visibility::Public, 12),
        variable("d", Visibility::Public, 2),
    ];
    let classes = [LibraryClass {
        variables: &variables,
        procedures: &[],
        ..thing()
    }];
    let library = build(&PROJECT, &classes).unwrap();
    let signatures = member_signatures(&variables, &[], &[]).unwrap();
    let found = &library.project.classes[0];
    assert_eq!(found.variables, signatures.variables);
    let places: Vec<_> = found
        .variables
        .iter()
        .map(|v| (v.getter.name.as_str(), v.getter.id, v.getter.vtable_offset))
        .collect();
    // Every variable takes a number; a `Variant` also takes a slot to `Set` it.
    assert_eq!(
        places,
        [("a", 0x4003_0000, 0x1C), ("c", 0x4003_0002, 0x24), ("d", 0x4003_0003, 0x30)]
    );
    let mut expected = class("Thing", 0x22, 1);
    expected.variables = signatures.variables;
    assert_eq!(library.project.classes, [expected]);
    assert_eq!(
        library.records,
        [InterfaceRecord {
            interface_ids: vec![Guid::from_u128(1)],
            source_ids: Vec::new(),
        }]
    );
    let mut next = 1u128;
    let calls = build_library(&library.project, &mut || {
        next += 1;
        Guid::from_u128(next)
    })
    .unwrap()
    .unwrap();
    assert_eq!(library.file, write_msft(&calls, encoding_rs::WINDOWS_1252).unwrap());
}
