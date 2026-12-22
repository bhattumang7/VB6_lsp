//! Reading the earlier component, and building the next version against what was read.

#[allow(dead_code)]
mod write_support;

use encoding_rs::WINDOWS_1252;
use vb6_typelib::write::*;
use write_support::*;

const CODE_PAGE: &encoding_rs::Encoding = WINDOWS_1252;

struct Libraries(Vec<(String, Vec<u8>)>);

impl ImportedLibraries for Libraries {
    fn library(&self, reference: &LibraryReference) -> Option<Vec<u8>> {
        self.0.iter().find(|(file, _)| reference.file.ends_with(file.as_str())).map(|(_, bytes)| bytes.clone())
    }
}

/// Ids handed out in order: `first`, `first + 1`, ...
fn guids(first: u128) -> impl FnMut() -> Guid {
    let mut next = first;
    move || {
        next += 1;
        guid(next - 1)
    }
}

/// The data of an id list resource.
fn ids(list: &[Guid]) -> Vec<u8> {
    let mut out = (16 * list.len() as u32).to_le_bytes().to_vec();
    list.iter().for_each(|id| out.extend(id.0));
    out
}

fn long() -> ProjectType {
    TypeDesc::Simple(3)
}

fn own(named: fn(String) -> NamedType, name: &str) -> ProjectType {
    TypeDesc::Named(named(name.into()))
}

fn param(name: &str, ty: ProjectType, passing: Passing) -> Parameter {
    Parameter { name: name.into(), ty, passing, optional: false, default: None, param_array: false }
}

fn procedure(name: &str, kind: ProcedureKind, params: Vec<Parameter>) -> ProcedureDeclaration {
    ProcedureDeclaration { name: name.into(), kind, visibility: Visibility::Public, params, attributes: Attributes::default() }
}

fn declarations() -> ClassDeclarations {
    let optional = Parameter {
        optional: true,
        default: Some(Value::Integer(3, 5)),
        ..param("x", long(), Passing::ByVal)
    };
    let mut item = procedure("Item", ProcedureKind::Function(TypeDesc::Simple(8)), vec![optional]);
    item.attributes = Attributes { member_id: Some(0), description: Some("the item".into()), help_context: 7, ..Default::default() };
    let take = vec![
        param("other", own(NamedType::Class, "Widget"), Passing::ByRef),
        param("form", TypeDesc::Named(NamedType::HostObject), Passing::ByRef),
        param("list", TypeDesc::SafeArray(Box::new(own(NamedType::Enum, "Colour"))), Passing::ByRef),
        param("at", own(NamedType::Record, "Point"), Passing::ByRef),
    ];
    ClassDeclarations {
        procedures: vec![item, procedure("Take", ProcedureKind::Sub, take)],
        events: vec![EventDeclaration {
            name: "Done".into(),
            params: vec![param("n", long(), Passing::ByVal)],
            attributes: Attributes::default(),
        }],
        ..Default::default()
    }
}

fn widget() -> Project {
    let mut class = class("Widget");
    class.types = vec![
        UserType {
            name: "Point".into(),
            id: None,
            body: UserTypeBody::Record(vec![
                ("x".into(), long()),
                ("cells".into(), TypeDesc::FixedArray(Box::new(long()), vec![(3, 1), (2, 0)])),
                ("tint".into(), own(NamedType::Enum, "Colour")),
            ]),
        },
        UserType {
            name: "Colour".into(),
            id: None,
            body: UserTypeBody::Enum(vec![("Red".into(), 1), ("Big".into(), -2_000_000_000)]),
        },
    ];
    project(vec![class])
}

/// Builds `project` against `earlier`.
fn build(
    project: &Project,
    declarations: &[ClassDeclarations],
    earlier: &EarlierLibrary,
    first_guid: u128,
) -> Result<CompatibleBuild, CompatibleError> {
    let input = CompatibilityInput { project, module_types: &[], imported_interface_name: &|_| "IThing".into(), code_page: WINDOWS_1252 };
    build_compatible_library(&input, declarations, earlier, &mut guids(first_guid))
}

fn first_version(project: &Project, declarations: &[ClassDeclarations]) -> (CompatibleBuild, Vec<u8>) {
    let none = EarlierLibrary { name: "Lib".into(), unmarked: false, types: vec![] };
    let built = build(project, declarations, &none, 0x9000).unwrap();
    let bytes = write_msft(built.calls.as_ref().unwrap(), CODE_PAGE).unwrap();
    (built, bytes)
}

fn read(file: &[u8], libraries: &Libraries) -> Result<EarlierLibrary, EarlierError> {
    read_earlier_library(file, libraries, CODE_PAGE)
}

/// The members the compiler publishes, as the earlier version's.
fn published(members: Vec<Member>) -> Vec<EarlierMember> {
    let host = TypeDesc::Named(NamedType::HostObject);
    members
        .into_iter()
        .map(|mut member| {
            for (_, element) in &mut member.params {
                // A pointer to an object of the environment is `Object` itself.
                if element.ty == TypeDesc::Pointer(Box::new(TypeDesc::Pointer(Box::new(host.clone())))) {
                    element.ty = TypeDesc::Pointer(Box::new(TypeDesc::Simple(9)));
                }
            }
            EarlierMember { explicit_id: member.id <= 0, member }
        })
        .collect()
}

fn component(bytes: Vec<u8>, extra: &[(&str, Vec<u8>)]) -> Vec<u8> {
    let mut resources = vec![("TYPELIB", bytes)];
    resources.extend(extra.iter().cloned());
    image(&resources)
}

#[test]
fn every_type_is_read_with_the_recorded_ids() {
    let declared = declarations();
    let (built, bytes) = first_version(&widget(), std::slice::from_ref(&declared));
    let record = built.records[0].clone();
    let (current, events_id) = (record.interface_ids[0], record.source_ids[0]);
    assert_eq!(current, guid(0x200));
    let file = component(
        bytes,
        &[
            ("_IID_WIDGET", ids(&[guid(0x71), guid(0x72)])),
            ("_SRCIID_Widget", ids(&[guid(0x81), events_id])),
        ],
    );
    let signatures = member_signatures(&declared.variables, &declared.procedures, &declared.events).unwrap();
    let interface = EarlierDispatch {
        source_ids: None,
        interface_ids: Some(vec![guid(0x71), guid(0x72)]),
        version: (1, 0),
        size: 36,
        members: published(signatures.procedures.into_iter().map(|p| p.member).collect()),
        broken_reference: false,
    };
    let events = EarlierDispatch {
        source_ids: Some(vec![guid(0x81), events_id]),
        interface_ids: None,
        version: (1, 0),
        size: 4,
        members: published(signatures.events)
            .into_iter()
            .map(|mut old| {
                old.member.result = element(TypeDesc::Simple(24), 0);
                old
            })
            .collect(),
        broken_reference: false,
    };
    let types = &built.project.classes[0].types;
    let ids_of = |name: &str| {
        // Enums are numbered in declaration order with the records.
        match name {
            "Point" => guid(0x9001),
            _ => guid(0x9002),
        }
    };
    assert_eq!(types.len(), 2);
    let identity = |id, name: &str| Some(InterfaceIdentity { id, name: name.into() });
    let entry = |name: &str, flags, id, kind| EarlierType { name: name.into(), flags, id, kind };
    let expected = EarlierLibrary {
        name: "Lib".into(),
        unmarked: false,
        types: vec![
            entry("_Widget", 0x11d0, current, EarlierKind::DispatchInterface(interface)),
            entry(
                "Widget",
                0x2,
                guid(0x100),
                EarlierKind::CoClass {
                    implemented: vec![
                        EarlierImplemented { flags: 1, interface: identity(current, "_Widget") },
                        EarlierImplemented { flags: 3, interface: identity(events_id, "__Widget") },
                    ],
                },
            ),
            entry("__Widget", 0x1090, events_id, EarlierKind::DispatchInterface(events)),
            entry(
                "Colour",
                0,
                ids_of("Colour"),
                EarlierKind::Enum(vec![("Red".into(), 1), ("Big".into(), -2_000_000_000)]),
            ),
            entry(
                "Point",
                0,
                ids_of("Point"),
                EarlierKind::Record(vec![
                    ("x".into(), long()),
                    ("cells".into(), TypeDesc::FixedArray(Box::new(long()), vec![(3, 1), (2, 0)])),
                    ("tint".into(), own(NamedType::Enum, "Colour")),
                ]),
            ),
        ],
    };
    assert_eq!(read(&file, &Libraries(vec![])), Ok(expected));
}

#[test]
fn an_unchanged_project_built_against_what_was_read_keeps_every_id_and_version() {
    let declared = [declarations()];
    let (built, bytes) = first_version(&widget(), &declared);
    let record = built.records[0].clone();
    let file = component(
        bytes,
        &[
            ("_IID_Widget", ids(&[guid(0x71), record.interface_ids[0]])),
            ("_SRCIID_Widget", ids(&record.source_ids)),
        ],
    );
    let earlier = read(&file, &Libraries(vec![])).unwrap();
    let mut next = widget();
    // The next version starts from ids of its own.
    next.version = built.project.version;
    next.classes[0].class_id = guid(0x500);
    next.classes[0].interface_id = guid(0x600);
    let again = build(&next, &declared, &earlier, 0xa000).unwrap();
    assert_eq!(again.project.version, built.project.version);
    assert_eq!(again.project.classes[0].version, (1, 0));
    assert_eq!(again.project.classes[0].class_id, guid(0x100));
    assert_eq!(again.project.classes[0].interface_id, guid(0x200));
    let ids: Vec<_> = again.project.classes[0].types.iter().map(|t| t.id).collect();
    assert_eq!(ids, vec![Some(guid(0x9001)), Some(guid(0x9002))]);
    assert_eq!(again.project.classes[0].procedures, built.project.classes[0].procedures);
    assert_eq!(again.project.classes[0].events, built.project.classes[0].events);
    assert_eq!(
        again.records,
        vec![InterfaceRecord { interface_ids: vec![guid(0x71), guid(0x200)], source_ids: record.source_ids }]
    );
}

#[test]
fn a_default_interface_without_its_list_ends_the_reading_of_interface_lists() {
    let project = project(vec![
        class("A"),
        Class { class_id: guid(0x101), interface_id: guid(0x201), ..class("B") },
        Class { class_id: guid(0x102), interface_id: guid(0x202), ..class("C") },
    ]);
    let declared = vec![ClassDeclarations::default(); 3];
    let (_, bytes) = first_version(&project, &declared);
    let file = component(bytes, &[("_IID_A", ids(&[guid(1)])), ("_IID_C", ids(&[guid(3)]))]);
    let earlier = read(&file, &Libraries(vec![])).unwrap();
    let lists: Vec<_> = earlier
        .types
        .iter()
        .filter_map(|t| match &t.kind {
            EarlierKind::DispatchInterface(found) => Some((t.name.as_str(), found.interface_ids.clone())),
            _ => None,
        })
        .collect();
    assert_eq!(lists, vec![("_A", Some(vec![guid(1)])), ("_B", None), ("_C", None)]);
}

#[test]
fn an_events_interface_without_its_list_has_no_source_ids() {
    let (_, bytes) = first_version(&widget(), &[declarations()]);
    let earlier = read(&component(bytes, &[("_IID_Widget", ids(&[guid(1)]))]), &Libraries(vec![])).unwrap();
    let EarlierKind::DispatchInterface(events) = &earlier.types[2].kind else {
        panic!("{:?}", earlier.types[2]);
    };
    assert_eq!((events.source_ids.clone(), events.interface_ids.clone()), (None, None));
    let result = build(&widget(), &[declarations()], &earlier, 0xa000);
    assert_eq!(result.err(), Some(CompatibleError::Compatibility(CompatibilityError::MissingInformation)));
}

#[test]
fn a_file_without_interface_id_resources_is_missing_information() {
    let (_, bytes) = first_version(&widget(), &[declarations()]);
    let none = Libraries(vec![]);
    let missing = Err(EarlierError::MissingInformation);
    assert_eq!(read(&bytes, &none), missing, "a type library alone records none");
    assert_eq!(read(&component(bytes.clone(), &[]), &none), missing);
    assert_eq!(read(&component(bytes.clone(), &[("_SRCIID_Widget", ids(&[guid(1)]))]), &none), missing);
}

#[test]
fn a_file_without_a_type_library_and_a_damaged_list_are_errors() {
    let none = Libraries(vec![]);
    assert_eq!(
        read(&image(&[("_IID_Widget", ids(&[guid(1)]))]), &none),
        Err(EarlierError::TypeLibrary(vb6_typelib::pe::LocateError::NoTypeLibrary))
    );
    let (_, bytes) = first_version(&widget(), &[declarations()]);
    let mut short = ids(&[guid(1)]);
    short[0] = 15;
    assert_eq!(
        read(&component(bytes, &[("_IID_Widget", short)]), &none),
        Err(EarlierError::Damaged("resource _IID_Widget".into()))
    );
}

fn outside_project() -> Project {
    let mut outside = project(vec![Class { class_id: guid(0x700), interface_id: guid(0x701), ..class("Thing") }]);
    outside.name = "Outside".into();
    outside.library_id = guid(0x702);
    outside
}

fn thing() -> NamedType {
    NamedType::Imported(ImportedType {
        library: guid(0x702),
        major: 2,
        minor: 2,
        lcid: 0,
        file: "outside.dll".into(),
        type_guid: guid(0x701),
        kind: ImportedKind::DispatchInterface,
        shape: Default::default(),
    })
}

#[test]
fn types_of_other_libraries_are_followed_into_them() {
    let none = EarlierLibrary { name: "Outside".into(), unmarked: false, types: vec![] };
    let built = build(&outside_project(), &[ClassDeclarations::default()], &none, 0x8000).unwrap();
    let outside = write_msft(built.calls.as_ref().unwrap(), CODE_PAGE).unwrap();

    let mut user = widget();
    user.classes[0].types.clear();
    user.classes[0].implements = vec![thing()];
    let declared = [ClassDeclarations {
        procedures: vec![procedure("Use", ProcedureKind::Sub, vec![param("t", TypeDesc::Named(thing()), Passing::ByVal)])],
        ..Default::default()
    }];
    let (_, bytes) = first_version(&user, &declared);
    let file = component(bytes, &[("_IID_Widget", ids(&[guid(1)]))]);

    let found = read(&file, &Libraries(vec![("outside.dll".into(), outside)])).unwrap();
    let EarlierKind::DispatchInterface(interface) = &found.types[0].kind else {
        panic!("{:?}", found.types[0]);
    };
    assert!(!interface.broken_reference);
    let signatures = member_signatures(&[], &declared[0].procedures, &[]).unwrap();
    // What was read says how the type is laid out in the library it was found in.
    let mut expected = published(signatures.procedures.into_iter().map(|p| p.member).collect());
    let TypeDesc::Pointer(inner) = &mut expected[0].member.params[0].1.ty else {
        panic!("{:?}", expected[0].member.params);
    };
    let TypeDesc::Named(NamedType::Imported(used)) = &mut **inner else {
        panic!("{inner:?}");
    };
    used.shape = TypeShape {
        index: 0,
        size: 4,
        alignment: 4,
        flags: 0x11d0,
        interface: Some(InterfaceShape {
            depth: 2,
            inherited: 7,
            functions: 0,
            table_size: 28,
            member_ids: vec![
                0x6000_0000, 0x6000_0001, 0x6000_0002,
                0x6001_0000, 0x6001_0001, 0x6001_0002, 0x6001_0003,
            ],
        }),
    };
    assert_eq!(interface.members, expected);
    let EarlierKind::CoClass { implemented } = &found.types[1].kind else {
        panic!("{:?}", found.types[1]);
    };
    assert_eq!(
        implemented[1],
        EarlierImplemented { flags: 0, interface: Some(InterfaceIdentity { id: guid(0x701), name: "_Thing".into() }) }
    );

    let missing = read(&file, &Libraries(vec![])).unwrap();
    let EarlierKind::DispatchInterface(interface) = &missing.types[0].kind else {
        panic!("{:?}", missing.types[0]);
    };
    assert_eq!((interface.broken_reference, interface.members.clone()), (true, vec![]));
    let EarlierKind::CoClass { implemented } = &missing.types[1].kind else {
        panic!("{:?}", missing.types[1]);
    };
    assert_eq!(implemented[1], EarlierImplemented { flags: 0, interface: None });
}

#[test]
fn a_date_default_is_read_back_as_a_date() {
    let optional = Parameter {
        optional: true,
        default: Some(Value::Date(36526.5)),
        ..param("d", TypeDesc::Simple(7), Passing::ByVal)
    };
    let declared = ClassDeclarations { procedures: vec![procedure("At", ProcedureKind::Sub, vec![optional])], ..Default::default() };
    let (built, bytes) = first_version(&project(vec![class("Widget")]), std::slice::from_ref(&declared));
    let record = &built.records[0];
    let resources = [
        ("_IID_Widget", ids(&[record.interface_ids[0]])),
        ("_SRCIID_Widget", ids(&record.source_ids)),
    ];
    let earlier = read(&component(bytes, &resources), &Libraries(vec![])).unwrap();
    let interface = earlier.types.iter().find(|ty| ty.name == "_Widget").unwrap();
    let EarlierKind::DispatchInterface(interface) = &interface.kind else {
        panic!("{:?}", interface.kind);
    };
    let params: Vec<_> = interface.members.iter().map(|old| old.member.params.clone()).collect();
    let expected = Element {
        ty: TypeDesc::Simple(7),
        flags: 0x31,
        default: Some(Value::Date(36526.5)),
    };
    assert_eq!(params, vec![vec![("d".to_string(), expected)]]);
}

#[test]
fn a_coclass_continued_without_its_interface_passes_on_only_the_class_id() {
    let declared = [declarations()];
    let (first, bytes) = first_version(&widget(), &declared);
    let record = first.records[0].clone();
    let resources = [
        ("_IID_Widget", ids(&[record.interface_ids[0]])),
        ("_SRCIID_Widget", ids(&record.source_ids)),
    ];
    let mut earlier = read(&component(bytes, &resources), &Libraries(vec![])).unwrap();
    earlier.types.retain(|ty| ty.name != "_Widget");

    let current = widget();
    let built = build(&current, &declared, &earlier, 0xa000).unwrap();
    let class = &built.project.classes[0];
    assert_eq!(class.class_id, first.project.classes[0].class_id);
    assert_eq!(class.interface_id, current.classes[0].interface_id);
    assert_eq!(class.compatibility, None);
    assert_eq!(class.version, current.classes[0].version);
    // The events interface is not kept either: it is given a new id, listed after the old one.
    let events = class.events.as_ref().unwrap().id;
    assert_eq!(events, guid(0xa001));
    assert_eq!(
        built.records[0],
        InterfaceRecord {
            interface_ids: vec![current.classes[0].interface_id],
            source_ids: vec![record.source_ids[0], events],
        }
    );
}

/// The default read back for a `Variant` parameter written with `written`, after the type the
/// file stores it under is changed from `from` to `to`.
fn retyped_default(written: Value, stored: &[u8], to: u8) -> Option<Value> {
    let optional = Parameter { optional: true, default: Some(written), ..param("d", TypeDesc::Simple(12), Passing::ByRef) };
    let declared = ClassDeclarations { procedures: vec![procedure("At", ProcedureKind::Sub, vec![optional])], ..Default::default() };
    let (built, mut bytes) = first_version(&project(vec![class("Widget")]), std::slice::from_ref(&declared));
    let at: Vec<usize> = (0..bytes.len()).filter(|&at| bytes[at..].starts_with(stored)).collect();
    assert_eq!(at.len(), 1);
    bytes[at[0]] = to;
    let record = &built.records[0];
    let resources = [
        ("_IID_Widget", ids(&[record.interface_ids[0]])),
        ("_SRCIID_Widget", ids(&record.source_ids)),
    ];
    let earlier = read(&component(bytes, &resources), &Libraries(vec![])).unwrap();
    let interface = earlier.types.iter().find(|ty| ty.name == "_Widget").unwrap();
    let EarlierKind::DispatchInterface(interface) = &interface.kind else {
        panic!("{:?}", interface.kind);
    };
    interface.members[0].member.params[0].1.default.clone()
}

#[test]
fn file_time_and_decimal_defaults_are_read_as_stored() {
    let number = 1234.5f64;
    let stored = [&[5, 0][..], &number.to_le_bytes()].concat();
    assert_eq!(retyped_default(Value::Double(number), &stored, 64), Some(Value::FileTime(number.to_bits())));

    // A string's length and its twelve characters are the sixteen bytes of a decimal.
    let stored = b"\x08\0\x0c\0\0\0abcdefghijkl";
    assert_eq!(
        retyped_default(Value::String("abcdefghijkl".into()), stored, 14),
        Some(Value::Decimal(*b"\x0c\0\0\0abcdefghijkl"))
    );
}
