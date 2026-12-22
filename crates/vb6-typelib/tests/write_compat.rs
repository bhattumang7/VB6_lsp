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
    earlier(name, HIDDEN, id, EarlierKind::DispatchInterface { source_ids: None })
}

fn event_interface(name: &str, sources: Option<Vec<Guid>>) -> EarlierType {
    earlier(name, HIDDEN, 0x30, EarlierKind::DispatchInterface { source_ids: sources })
}

fn entry(flags: u16, id: u128, name: &str) -> EarlierImplemented {
    EarlierImplemented { flags, interface: Some(InterfaceIdentity { id: guid(id), name: name.into() }) }
}

fn library(types: Vec<EarlierType>) -> EarlierLibrary {
    EarlierLibrary { name: "Lib".into(), types }
}

fn run_with(
    project: &Project,
    enums: &[String],
    records: &[String],
    types: Vec<EarlierType>,
) -> Result<Matching, CompatibilityError> {
    let input = CompatibilityInput {
        project,
        module_enums: enums,
        module_records: records,
        imported_interface_name: &|_| "IOutside".to_string(),
    };
    match_earlier_types(&input, &library(types))
}

fn run(project: &Project, types: Vec<EarlierType>) -> Result<Matching, CompatibilityError> {
    run_with(project, &[], &[], types)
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
fn a_control_project_does_not_hold_a_class_to_creation() {
    let mut control = project(vec![widget(Instancing::PublicNotCreatable)]);
    control.control_project = true;
    let matched = run(&control, plain_pair(CANCREATE)).unwrap();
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
fn an_unhidden_interface_of_a_control_project_that_is_gone_is_reported() {
    let types = vec![earlier("_Widget", 0, 0x20, EarlierKind::DispatchInterface { source_ids: None })];
    assert_eq!(run(&project(vec![]), types), broken(Incompatibility::MissingInterface { name: "_Widget".into() }));
    let mut control = project(vec![]);
    control.control_project = true;
    let types = vec![earlier("Widget", 0, 0x20, EarlierKind::DispatchInterface { source_ids: None })];
    assert_eq!(run(&control, types), broken(Incompatibility::MissingClass { name: "Widget".into() }));
}

#[test]
fn enums_and_records_continue_declarations_of_the_same_kind() {
    let mut class = widget(Instancing::MultiUse);
    class.types = vec![
        UserType { name: "Colour".into(), id: None, body: UserTypeBody::Enum(vec![]) },
        UserType { name: "Point".into(), id: None, body: UserTypeBody::Record(vec![]) },
    ];
    let mut types = plain_pair(CANCREATE);
    types.push(earlier("Colour", 0, 1, EarlierKind::Enum));
    types.push(earlier("Point", 0, 2, EarlierKind::Record));
    types.push(earlier("Size", 0, 3, EarlierKind::Enum));
    types.push(earlier("Rect", 0, 4, EarlierKind::Record));
    let matched = run_with(&project(vec![class]), &["size".into()], &["rect".into()], types).unwrap();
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
        run(&none, vec![earlier("Colour", 0, 1, EarlierKind::Enum)]),
        broken(Incompatibility::MissingEnum { name: "Colour".into() })
    );
    assert_eq!(
        run_with(&none, &["Point".into()], &[], vec![earlier("Point", 0, 1, EarlierKind::Record)]),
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
fn a_control_project_matches_an_unhidden_interface_without_an_underscore() {
    let mut control = project(vec![widget(Instancing::MultiUse)]);
    control.control_project = true;
    let types = vec![earlier("Widget", 0, 0x20, EarlierKind::DispatchInterface { source_ids: None })];
    let matched = run(&control, types).unwrap();
    assert_eq!(matched.classes[0].interface, Some((0, guid(0x20))));
}
