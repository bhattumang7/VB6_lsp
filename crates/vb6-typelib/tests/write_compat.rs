#[allow(dead_code)]
mod write_support;

use vb6_typelib::write::*;
use write_support::*;

const APPOBJECT: u16 = 0x1;
const CANCREATE: u16 = 0x2;
const HIDDEN: u16 = 0x10;

fn earlier(name: &str, flags: u16, id: u128, kind: EarlierKind) -> EarlierType {
    EarlierType { name: name.into(), flags, id: guid(id), kind }
}

fn coclass(name: &str, flags: u16, id: u128, implemented: Vec<EarlierImplemented>) -> EarlierType {
    earlier(name, flags, id, EarlierKind::CoClass { implemented })
}

fn interface(name: &str, id: u128) -> EarlierType {
    earlier(name, HIDDEN, id, EarlierKind::DispatchInterface(EarlierDispatch::default()))
}

fn event_interface(name: &str, sources: Option<Vec<Guid>>) -> EarlierType {
    earlier(name, HIDDEN, 0x30, EarlierKind::DispatchInterface(EarlierDispatch { source_ids: sources, ..Default::default() }))
}

fn entry(flags: u16, id: u128, name: &str) -> EarlierImplemented {
    EarlierImplemented { flags, interface: Some(InterfaceIdentity { id: guid(id), name: name.into() }) }
}

fn old_enum(constants: &[(&str, i32)]) -> EarlierKind {
    EarlierKind::Enum(constants.iter().map(|(n, v)| (n.to_string(), *v)).collect())
}

fn old_record(fields: Vec<(&str, ProjectType)>) -> EarlierKind {
    EarlierKind::Record(fields.into_iter().map(|(n, t)| (n.to_string(), t)).collect())
}

fn library(types: Vec<EarlierType>) -> EarlierLibrary {
    EarlierLibrary { name: "Lib".into(), unmarked: false, types }
}

/// The result for an earlier library that lacks the mark of the tool that makes components.
fn run_unmarked(project: &Project, types: Vec<EarlierType>) -> Result<Matching, CompatibilityError> {
    let input = CompatibilityInput {
        project,
        module_types: &[],
        imported_interface_name: &|_| "IOutside".to_string(),
        code_page: encoding_rs::WINDOWS_1252,
    };
    match_earlier_types(&input, &EarlierLibrary { unmarked: true, ..library(types) })
}

fn run_with(
    project: &Project,
    module_types: &[UserType],
    types: Vec<EarlierType>,
) -> Result<Matching, CompatibilityError> {
    let input = CompatibilityInput {
        project,
        module_types,
        imported_interface_name: &|_| "IOutside".to_string(),
        code_page: encoding_rs::WINDOWS_1252,
    };
    match_earlier_types(&input, &library(types))
}

fn run(project: &Project, types: Vec<EarlierType>) -> Result<Matching, CompatibilityError> {
    run_with(project, &[], types)
}

fn broken(what: Incompatibility) -> Result<Matching, CompatibilityError> {
    Err(CompatibilityError::Incompatible(what))
}

fn widget(instancing: Instancing) -> Class {
    Class { kind: class_kind(instancing), ..class("Widget") }
}

fn plain_pair(flags: u16) -> Vec<EarlierType> {
    vec![interface("_Widget", 0x20), coclass("Widget", flags, 0x10, vec![])]
}

#[test]
fn a_class_continues_its_interface_coclass_and_events() {
    let mut class = widget(Instancing::MultiUse);
    class.events = Some(EventSet { id: guid(0x300), events: vec![] });
    let mut types = plain_pair(CANCREATE);
    types.push(event_interface("__Widget", Some(vec![guid(0x30), guid(0x31)])));
    assert_eq!(
        run(&project(vec![class]), types),
        Ok(Matching {
            classes: vec![ClassMatch {
                interface: Some((0, guid(0x20))),
                coclass: Some((1, guid(0x10))),
                events: Some((2, vec![guid(0x30), guid(0x31)])),
            }],
            user_types: vec![],
            new_minor_version: false,
        })
    );
}

#[test]
fn class_names_are_compared_ignoring_case() {
    let types = vec![interface("_WIDGET", 0x20), coclass("widget", CANCREATE, 0x10, vec![])];
    let matched = run(&project(vec![widget(Instancing::MultiUse)]), types).unwrap();
    assert_eq!(matched.classes[0].interface, Some((0, guid(0x20))));
    assert_eq!(matched.classes[0].coclass, Some((1, guid(0x10))));
}

#[test]
fn the_project_name_must_be_the_library_name() {
    let mut renamed = project(vec![]);
    renamed.name = "Other".into();
    assert_eq!(
        run(&renamed, vec![]),
        broken(Incompatibility::ProjectName { earlier: "Lib".into(), current: "Other".into() })
    );
}

#[test]
fn an_added_type_calls_for_a_new_minor_version() {
    let added = Class { name: "Gadget".into(), ..class("Gadget") };
    let matched = run(&project(vec![widget(Instancing::MultiUse), added]), plain_pair(CANCREATE)).unwrap();
    assert!(matched.new_minor_version);
    assert_eq!(matched.classes[1], ClassMatch::default());
}

#[test]
fn hidden_aliases_are_not_counted_or_matched() {
    let mut types = plain_pair(CANCREATE);
    types.push(earlier("Old", HIDDEN, 1, EarlierKind::Alias));
    assert!(!run(&project(vec![widget(Instancing::MultiUse)]), types).unwrap().new_minor_version);
}

#[test]
fn a_visible_alias_that_is_gone_is_reported() {
    let types = vec![earlier("Old", 0, 1, EarlierKind::Alias)];
    assert_eq!(run(&project(vec![]), types), broken(Incompatibility::MissingInterface { name: "Old".into() }));
}

#[test]
fn a_missing_class_is_reported_at_its_coclass() {
    assert_eq!(
        run(&project(vec![]), plain_pair(CANCREATE)),
        broken(Incompatibility::MissingClass { name: "Widget".into() })
    );
}

#[test]
fn a_class_made_private_that_could_not_be_created_is_missing() {
    assert_eq!(
        run(&project(vec![widget(Instancing::Private)]), plain_pair(0)),
        broken(Incompatibility::MissingClass { name: "Widget".into() })
    );
}

#[test]
fn creation_may_not_be_taken_away() {
    for instancing in [Instancing::PublicNotCreatable, Instancing::Private] {
        assert_eq!(
            run(&project(vec![widget(instancing)]), plain_pair(CANCREATE)),
            broken(Incompatibility::NoLongerCreatable { class: "Widget".into() })
        );
    }
}

#[test]
fn creation_may_be_added() {
    let matched = run(&project(vec![widget(Instancing::MultiUse)]), plain_pair(0)).unwrap();
    assert_eq!(matched.classes[0].coclass, Some((1, guid(0x10))));
}

#[test]
fn an_unmarked_library_does_not_hold_a_class_to_creation() {
    let project = project(vec![widget(Instancing::PublicNotCreatable)]);
    let matched = run_unmarked(&project, plain_pair(CANCREATE)).unwrap();
    assert_eq!(matched.classes[0].coclass, Some((1, guid(0x10))));
}

#[test]
fn a_global_class_must_stay_global() {
    let project = project(vec![widget(Instancing::MultiUse)]);
    assert_eq!(
        run(&project, plain_pair(CANCREATE | APPOBJECT)),
        broken(Incompatibility::NoLongerGlobal { class: "Widget".into() })
    );
}

#[test]
fn a_global_class_that_stays_global_matches() {
    let project = project(vec![widget(Instancing::GlobalMultiUse)]);
    let matched = run(&project, plain_pair(CANCREATE | APPOBJECT)).unwrap();
    assert_eq!(matched.classes[0].coclass, Some((1, guid(0x10))));
}

#[test]
fn a_global_class_that_could_not_be_created_and_now_can_is_reported_as_no_longer_global() {
    let project = project(vec![widget(Instancing::MultiUse)]);
    assert_eq!(
        run(&project, vec![coclass("Widget", APPOBJECT, 0x10, vec![])]),
        broken(Incompatibility::NoLongerGlobal { class: "Widget".into() })
    );
}

#[test]
fn a_missing_events_interface_is_reported() {
    let mut types = plain_pair(CANCREATE);
    types.push(event_interface("__Widget", Some(vec![])));
    assert_eq!(
        run(&project(vec![]), types[2..].to_vec()),
        broken(Incompatibility::MissingEventInterface { class: "Widget".into() })
    );
}

#[test]
fn an_events_interface_needs_its_recorded_source_ids() {
    assert_eq!(
        run(&project(vec![widget(Instancing::MultiUse)]), vec![event_interface("__Widget", None)]),
        Err(CompatibilityError::MissingInformation)
    );
}

#[test]
fn an_unhidden_interface_of_an_unmarked_library_that_is_gone_is_reported() {
    let types = vec![earlier("_Widget", 0, 0x20, EarlierKind::DispatchInterface(EarlierDispatch::default()))];
    assert_eq!(run(&project(vec![]), types), broken(Incompatibility::MissingInterface { name: "_Widget".into() }));
    let types = vec![earlier("Widget", 0, 0x20, EarlierKind::DispatchInterface(EarlierDispatch::default()))];
    assert_eq!(run_unmarked(&project(vec![]), types), broken(Incompatibility::MissingClass { name: "Widget".into() }));
}

#[test]
fn enums_and_records_continue_declarations_of_the_same_kind() {
    let mut class = widget(Instancing::MultiUse);
    class.types = vec![
        UserType { name: "Colour".into(), id: None, body: UserTypeBody::Enum(vec![]) },
        UserType { name: "Point".into(), id: None, body: UserTypeBody::Record(vec![]) },
    ];
    let mut types = plain_pair(CANCREATE);
    types.push(earlier("Colour", 0, 1, old_enum(&[])));
    types.push(earlier("Point", 0, 2, old_record(vec![])));
    types.push(earlier("Size", 0, 3, old_enum(&[])));
    types.push(earlier("Rect", 0, 4, old_record(vec![])));
    let outside = [enum_type("size", &[]), record_type("rect", vec![])];
    let matched = run_with(&project(vec![class]), &outside, types).unwrap();
    assert_eq!(
        matched.user_types,
        vec![
            UserTypeMatch { name: "Colour".into(), earlier: 2 },
            UserTypeMatch { name: "Point".into(), earlier: 3 },
            UserTypeMatch { name: "Size".into(), earlier: 4 },
            UserTypeMatch { name: "Rect".into(), earlier: 5 },
        ]
    );
    // Enums and records outside object modules are not published.
    assert!(matched.new_minor_version);
}

#[test]
fn missing_enums_and_records_are_reported() {
    let none = project(vec![]);
    assert_eq!(
        run(&none, vec![earlier("Colour", 0, 1, old_enum(&[]))]),
        broken(Incompatibility::MissingEnum { name: "Colour".into() })
    );
    assert_eq!(
        run_with(&none, &[enum_type("Point", &[])], vec![earlier("Point", 0, 1, old_record(vec![]))]),
        broken(Incompatibility::MissingRecord { name: "Point".into() })
    );
}

fn implementing(implements: Vec<NamedType>) -> Class {
    Class { implements, ..widget(Instancing::MultiUse) }
}

fn imported() -> NamedType {
    NamedType::Imported(ImportedType {
        library: guid(0x500),
        major: 1,
        minor: 0,
        lcid: 0,
        file: "outside.dll".into(),
        type_guid: guid(0x501),
        kind: ImportedKind::Interface,
        shape: Default::default(),
    })
}

#[test]
fn an_implemented_interface_is_the_same_by_id_or_by_name() {
    let project = project(vec![implementing(vec![imported()])]);
    for wanted in [entry(0, 0x501, "IRenamed"), entry(0, 0x999, "_IOUTSIDE")] {
        let types = vec![coclass("Widget", CANCREATE, 0x10, vec![entry(1, 0x20, "_Widget"), wanted])];
        assert_eq!(run(&project, types).unwrap().classes[0].coclass, Some((0, guid(0x10))));
    }
}

#[test]
fn an_implemented_class_has_the_id_it_continues() {
    let base = Class { name: "Base".into(), ..class("Base") };
    let project = project(vec![base, implementing(vec![NamedType::Class("Base".into())])]);
    let types = vec![interface("_Base", 0x40), coclass("Widget", CANCREATE, 0x10, vec![entry(0, 0x40, "IRenamed")])];
    assert_eq!(run(&project, types).unwrap().classes[1].coclass, Some((1, guid(0x10))));
}

#[test]
fn an_interface_no_longer_implemented_is_reported() {
    let types = vec![coclass("Widget", CANCREATE, 0x10, vec![entry(0, 0x999, "_IGone")])];
    assert_eq!(
        run(&project(vec![implementing(vec![imported()])]), types),
        broken(Incompatibility::MissingImplements { class: "Widget".into(), interface: "IGone".into() })
    );
}

#[test]
fn an_implemented_interface_that_cannot_be_found_stops_matching() {
    let types = vec![coclass("Widget", CANCREATE, 0x10, vec![EarlierImplemented { flags: 0, interface: None }])];
    assert_eq!(
        run(&project(vec![widget(Instancing::MultiUse)]), types),
        Err(CompatibilityError::BadImplementsReference)
    );
}

#[test]
fn a_creatable_module_that_is_not_published_is_reported_as_now_creatable() {
    let designer = Class { kind: ModuleKind::Designer { public: false, creatable: true }, ..class("Widget") };
    assert_eq!(
        run(&project(vec![designer]), plain_pair(0)),
        broken(Incompatibility::NowCreatable { class: "Widget".into() })
    );
}

#[test]
fn an_unmarked_library_matches_an_unhidden_interface_without_an_underscore() {
    let project = project(vec![widget(Instancing::MultiUse)]);
    let types = vec![earlier("Widget", 0, 0x20, EarlierKind::DispatchInterface(EarlierDispatch::default()))];
    let matched = run_unmarked(&project, types).unwrap();
    assert_eq!(matched.classes[0].interface, Some((0, guid(0x20))));
}

/// The result for a library of one declaration, continued by one declaration outside object
/// modules. The library then holds as many types as expected: none.
fn incompatible<T>(what: Incompatibility) -> Result<T, CompatibilityError> {
    Err(CompatibilityError::Incompatible(what))
}

#[test]
fn an_enumeration_keeps_its_constants_and_their_values() {
    let old = || old_enum(&[("Red", 1), ("Green", 2)]);
    let now = |constants: &[(&str, i32)]| with_type(old(), "Colour", enum_type("Colour", constants));
    let changed = || incompatible(Incompatibility::EnumChanged { name: "Colour".into() });

    assert_eq!(now(&[("Red", 1), ("Green", 2)]), Ok(false));
    assert_eq!(now(&[("GREEN", 2), ("red", 1)]), Ok(false));
    assert_eq!(now(&[("Red", 1), ("Green", 3)]), changed());
    assert_eq!(now(&[("Red", 1), ("Blue", 2)]), changed());
    assert_eq!(now(&[("Red", 1)]), changed());
}

/// A class with one enumeration, so that the earlier library holds exactly the expected types.
fn publishing(body: UserType) -> Project {
    let mut class = widget(Instancing::MultiUse);
    class.types = vec![body];
    project(vec![class])
}

fn with_type(old: EarlierKind, name: &str, new: UserType) -> Result<bool, CompatibilityError> {
    let mut types = plain_pair(CANCREATE);
    types.push(earlier(name, 0, 1, old));
    run(&publishing(new), types).map(|matched| matched.new_minor_version)
}

#[test]
fn an_enumeration_with_more_constants_calls_for_a_new_minor_version() {
    let old = || old_enum(&[("Red", 1)]);
    let same = enum_type("Colour", &[("Red", 1)]);
    let more = enum_type("Colour", &[("Blue", 0), ("Red", 1)]);
    assert_eq!(with_type(old(), "Colour", same), Ok(false));
    assert_eq!(with_type(old(), "Colour", more), Ok(true));
}

#[test]
fn what_an_enum_or_record_outside_object_modules_holds_is_not_compared() {
    let outside = [enum_type("Colour", &[("Blue", 7)]), record_type("Point", vec![])];
    let types = vec![
        earlier("Colour", 0, 1, old_enum(&[("Red", 1)])),
        earlier("Point", 0, 2, EarlierKind::BrokenRecord(MissingType::Library)),
    ];
    let matched = run_with(&project(vec![]), &outside, types).unwrap();
    assert_eq!(
        matched,
        Matching {
            classes: vec![],
            user_types: vec![
                UserTypeMatch { name: "Colour".into(), earlier: 0 },
                UserTypeMatch { name: "Point".into(), earlier: 1 },
            ],
            // Neither is among the types the project is expected to publish.
            new_minor_version: true,
        }
    );
}

#[test]
fn a_record_with_a_field_of_a_missing_type_reports_what_is_missing() {
    for missing in [MissingType::Library, MissingType::Type] {
        let found = with_type(EarlierKind::BrokenRecord(missing), "Point", record_type("Point", vec![]));
        assert_eq!(found, Err(CompatibilityError::UnresolvedFieldType(missing)));
    }
}

#[test]
fn each_failure_has_the_number_a_command_line_make_reports() {
    let changed = Incompatibility::MissingClass { name: "Widget".into() };
    let numbers = [
        CompatibilityError::Incompatible(changed),
        CompatibilityError::MissingInformation,
        CompatibilityError::BadImplementsReference,
        CompatibilityError::UnresolvedReference,
        CompatibilityError::UnresolvedFieldType(MissingType::Library),
        CompatibilityError::UnresolvedFieldType(MissingType::Type),
    ]
    .map(|error| error.number());
    assert_eq!(numbers, [0x800a_c457, 0x800a_9da6, 0x800a_9db5, 0x800a_9db6, 0x800a_0030, 0x800a_9db3]);
}

#[test]
fn a_user_defined_type_keeps_its_fields() {
    let long = || TypeDesc::Simple(3);
    let text = || TypeDesc::Simple(8);
    let old = || old_record(vec![("X", long()), ("Name", text())]);
    let now = |fields| with_type(old(), "Point", record_type("Point", fields));
    let changed = || incompatible(Incompatibility::RecordChanged { name: "Point".into() });

    assert_eq!(now(vec![("x", long()), ("NAME", text())]), Ok(false));
    assert_eq!(now(vec![("Name", text()), ("X", long())]), changed());
    assert_eq!(now(vec![("X", long()), ("Title", text())]), changed());
    assert_eq!(now(vec![("X", text()), ("Name", text())]), changed());
    assert_eq!(now(vec![("X", long()), ("Name", TypeDesc::SafeArray(Box::new(text())))]), changed());
    assert_eq!(now(vec![("X", long())]), changed());
    assert_eq!(now(vec![("X", long()), ("Name", text()), ("Y", long())]), changed());
}

#[test]
fn named_types_are_the_same_by_name_in_the_project_and_by_id_outside_it() {
    let class = |name: &str| NamedType::Class(name.into());
    let same = |a: &NamedType, b: &NamedType| same_named_type(a, b, encoding_rs::WINDOWS_1252);
    assert!(same(&class("Widget"), &class("WIDGET")));
    assert!(!same(&class("Widget"), &class("Gadget")));
    assert!(same(&NamedType::Enum("E".into()), &NamedType::Enum("e".into())));
    assert!(same(&NamedType::Record("R".into()), &NamedType::Record("r".into())));
    assert!(!same(&NamedType::Record("R".into()), &NamedType::Enum("R".into())));

    let outside = imported_type(ImportedKind::Interface);
    let moved = ImportedType { file: "p.tlb".into(), ..outside.clone() };
    let other = ImportedType { type_guid: guid(0x999), ..outside.clone() };
    assert!(same(&NamedType::Imported(outside.clone()), &NamedType::Imported(moved.clone())));
    // Another version of the library, in which the type is laid out differently.
    let mut later = ImportedType { major: outside.major + 1, minor: outside.minor + 1, ..outside.clone() };
    later.shape.size += 4;
    assert!(same(&NamedType::Imported(outside.clone()), &NamedType::Imported(later)));
    assert!(!same(&NamedType::Imported(outside.clone()), &NamedType::Imported(other.clone())));
    assert!(same(&NamedType::ObjectAlias(outside.clone()), &NamedType::ObjectAlias(moved)));
    assert!(!same(&NamedType::ObjectAlias(outside), &NamedType::ObjectAlias(other)));
}

/// The project's name is compared as text; a class is looked up among the project's names,
/// where a sharp s and its two-letter spelling hash differently.
#[cfg(windows)]
#[test]
fn a_looked_up_name_must_hash_alike_and_a_compared_one_need_not() {
    let mut renamed = project(vec![]);
    renamed.name = "Straße".into();
    let input = CompatibilityInput {
        project: &renamed,
        module_types: &[],
        imported_interface_name: &|_| unreachable!(),
        code_page: encoding_rs::WINDOWS_1252,
    };
    let earlier_library = EarlierLibrary { name: "STRASSE".into(), ..library(vec![]) };
    assert_eq!(
        match_earlier_types(&input, &earlier_library),
        Ok(Matching { classes: vec![], user_types: vec![], new_minor_version: false })
    );

    let class = Class { name: "Straße".into(), ..widget(Instancing::MultiUse) };
    let types = vec![interface("_Strasse", 0x20), coclass("Strasse", CANCREATE, 0x10, vec![])];
    assert_eq!(run(&project(vec![class]), types), broken(Incompatibility::MissingClass { name: "Strasse".into() }));
}
