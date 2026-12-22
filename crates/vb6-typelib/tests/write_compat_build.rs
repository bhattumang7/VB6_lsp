//! A whole library built compatible with an earlier one.

#[allow(dead_code)]
mod write_support;

use encoding_rs::WINDOWS_1252;
use vb6_typelib::write::*;
use write_support::*;

const CANCREATE: u16 = 0x2;
const HIDDEN: u16 = 0x10;
const HRESULT: u16 = 25;

/// Ids handed out by the builder, in order: 0x9000, 0x9001, ...
fn guids() -> impl FnMut() -> Guid {
    let mut next = 0x9000;
    move || {
        next += 1;
        guid(next - 1)
    }
}

fn method(name: &str, id: i32, slot: u16) -> Member {
    Member {
        name: name.into(),
        id,
        kind: FunctionKind::PureVirtual,
        invoke: InvokeKind::Method,
        calling_convention: 4,
        params: vec![],
        optional_params: 0,
        vtable_offset: slot,
        result: element(TypeDesc::Simple(HRESULT), 0),
        flags: 0,
        doc_string: None,
        help_context: 0,
    }
}

fn event(name: &str, id: i32) -> Member {
    Member { kind: FunctionKind::Dispatch, ..method(name, id, 0) }
}

fn sub(name: &str) -> ProcedureDeclaration {
    ProcedureDeclaration {
        name: name.into(),
        kind: ProcedureKind::Sub,
        visibility: Visibility::Public,
        params: vec![],
        attributes: Attributes::default(),
    }
}

fn raised(name: &str) -> EventDeclaration {
    EventDeclaration { name: name.into(), params: vec![], attributes: Attributes::default() }
}

fn subs(names: &[&str]) -> ClassDeclarations {
    ClassDeclarations { procedures: names.iter().map(|n| sub(n)).collect(), ..Default::default() }
}

/// The earlier `_Widget` with one method `A`, at version 1.4 and with one superseded id.
fn old_interface(name: &str, id: u128) -> EarlierType {
    let found = EarlierDispatch {
        source_ids: None,
        interface_ids: Some(vec![guid(id + 1), guid(0xdead)]),
        version: (1, 4),
        size: 32,
        members: vec![EarlierMember { member: method("A", 0x6003_0000, 28), explicit_id: false }],
        broken_reference: false,
    };
    EarlierType { name: format!("_{name}"), flags: HIDDEN, id: guid(id), kind: EarlierKind::DispatchInterface(found) }
}

fn old_coclass(name: &str, id: u128) -> EarlierType {
    let kind = EarlierKind::CoClass { implemented: vec![] };
    EarlierType { name: name.into(), flags: CANCREATE, id: guid(id), kind }
}

fn old_events(members: &[&str]) -> EarlierType {
    let members = (1..)
        .zip(members)
        .map(|(id, name)| {
            let member = Member { result: element(TypeDesc::Simple(24), 0), ..event(name, id) };
            EarlierMember { member, explicit_id: false }
        })
        .collect();
    let found = EarlierDispatch {
        source_ids: Some(vec![guid(0x31), guid(0xbeef)]),
        version: (1, 4),
        members,
        ..Default::default()
    };
    EarlierType { name: "__Widget".into(), flags: HIDDEN, id: guid(0x30), kind: EarlierKind::DispatchInterface(found) }
}

fn old_widget() -> Vec<EarlierType> {
    vec![old_interface("Widget", 0x20), old_coclass("Widget", 0x10)]
}

fn build(
    project: &Project,
    declarations: &[ClassDeclarations],
    types: Vec<EarlierType>,
) -> Result<CompatibleBuild, CompatibleError> {
    let input = CompatibilityInput { project, module_types: &[], imported_interface_name: &|_| unreachable!(), code_page: WINDOWS_1252 };
    let earlier = EarlierLibrary { name: "Lib".into(), unmarked: false, types };
    build_compatible_library(&input, declarations, &earlier, &mut guids())
}

/// The build that results when the project comes out as `expected`.
fn built(expected: Project, records: Vec<InterfaceRecord>) -> CompatibleBuild {
    let calls = build_library(&expected, &mut || unreachable!("every id is settled")).unwrap();
    CompatibleBuild { project: expected, records, calls }
}

fn public(name: &str, id: i32, slot: u16) -> Procedure {
    Procedure { public: true, member: method(name, id, slot) }
}

fn record(interface_ids: &[u128], source_ids: &[u128]) -> InterfaceRecord {
    let all = |ids: &[u128]| ids.iter().map(|&id| guid(id)).collect();
    InterfaceRecord { interface_ids: all(interface_ids), source_ids: all(source_ids) }
}

/// `Widget` as it is expected to continue the earlier one.
fn continued_widget(interface_id: u128, old_ids: &[u128], minor: u16, procedures: Vec<Procedure>) -> Class {
    Class {
        class_id: guid(0x10),
        interface_id: guid(interface_id),
        version: (1, minor),
        compatibility: Some(Compatibility { position: 0, old_interface_ids: old_ids.iter().map(|&i| guid(i)).collect() }),
        procedures,
        ..class("Widget")
    }
}

#[test]
fn an_unchanged_class_keeps_its_ids_and_versions() {
    let found = build(&project(vec![class("Widget")]), &[subs(&["A"])], old_widget()).unwrap();
    let widget = continued_widget(0x20, &[0x21], 4, vec![public("A", 0x6003_0000, 28)]);
    assert_eq!(found, built(project(vec![widget]), vec![record(&[0x21, 0x20], &[])]));
}

#[test]
fn a_grown_class_gets_a_new_interface_id_and_keeps_the_old_one_as_an_alias() {
    let found = build(&project(vec![class("Widget")]), &[subs(&["A", "B"])], old_widget()).unwrap();
    let procedures = vec![public("A", 0x6003_0000, 28), public("B", 0x6003_0001, 32)];
    let widget = continued_widget(0x9000, &[0x21, 0x20], 5, procedures);
    let expected = Project { version: (2, 2), ..project(vec![widget]) };
    assert_eq!(found, built(expected, vec![record(&[0x21, 0x20, 0x9000], &[])]));
}

#[test]
fn a_new_class_raises_only_the_library_version() {
    let other = Class { class_id: guid(0x101), interface_id: guid(0x201), ..class("Other") };
    let input = project(vec![class("Widget"), other.clone()]);
    let found = build(&input, &[subs(&["A"]), subs(&["C"])], old_widget()).unwrap();
    let widget = continued_widget(0x20, &[0x21], 4, vec![public("A", 0x6003_0000, 28)]);
    let other = Class { procedures: vec![public("C", 0x6003_0000, 28)], ..other };
    let expected = Project { version: (2, 2), ..project(vec![widget, other]) };
    assert_eq!(found, built(expected, vec![record(&[0x21, 0x20], &[]), record(&[0x201], &[])]));
}

fn eventful(events: &[&str]) -> (Project, ClassDeclarations, Vec<EarlierType>) {
    let widget = Class { events: Some(EventSet { id: guid(0x300), events: vec![] }), ..class("Widget") };
    let declared = ClassDeclarations { events: events.iter().map(|n| raised(n)).collect(), ..subs(&["A"]) };
    let mut types = old_widget();
    types.push(old_events(&["E"]));
    (project(vec![widget]), declared, types)
}

#[test]
fn unchanged_events_keep_their_id() {
    let (input, declared, types) = eventful(&["E"]);
    let found = build(&input, &[declared], types).unwrap();
    let mut widget = continued_widget(0x20, &[0x21], 4, vec![public("A", 0x6003_0000, 28)]);
    widget.events = Some(EventSet { id: guid(0x30), events: vec![event("E", 1)] });
    assert_eq!(found, built(project(vec![widget]), vec![record(&[0x21, 0x20], &[0x31, 0x30])]));
}

#[test]
fn a_new_event_changes_both_interfaces() {
    let (input, declared, types) = eventful(&["E", "F"]);
    let found = build(&input, &[declared], types).unwrap();
    let mut widget = continued_widget(0x9000, &[0x21, 0x20], 5, vec![public("A", 0x6003_0000, 28)]);
    widget.events = Some(EventSet { id: guid(0x9001), events: vec![event("E", 1), event("F", 2)] });
    let expected = Project { version: (2, 2), ..project(vec![widget]) };
    let records = vec![record(&[0x21, 0x20, 0x9000], &[0x31, 0x30, 0x9001])];
    assert_eq!(found, built(expected, records));
}

#[test]
fn events_a_class_gains_leave_its_interface_alone() {
    let widget = Class { events: Some(EventSet { id: guid(0x300), events: vec![] }), ..class("Widget") };
    let declared = ClassDeclarations { events: vec![raised("E")], ..subs(&["A"]) };
    let found = build(&project(vec![widget]), &[declared], old_widget()).unwrap();
    let mut widget = continued_widget(0x20, &[0x21], 4, vec![public("A", 0x6003_0000, 28)]);
    widget.events = Some(EventSet { id: guid(0x300), events: vec![event("E", 1)] });
    let expected = Project { version: (2, 2), ..project(vec![widget]) };
    assert_eq!(found, built(expected, vec![record(&[0x21, 0x20], &[0x300])]));
}

#[test]
fn an_interface_without_its_coclass_does_not_keep_its_id() {
    let found = build(&project(vec![class("Widget")]), &[subs(&["A"])], vec![old_interface("Widget", 0x20)]).unwrap();
    let mut widget = continued_widget(0x9000, &[0x21, 0x20], 4, vec![public("A", 0x6003_0000, 28)]);
    widget.class_id = guid(0x100);
    let expected = Project { version: (2, 2), ..project(vec![widget]) };
    assert_eq!(found, built(expected, vec![record(&[0x21, 0x20, 0x9000], &[])]));
}

fn colour(constants: &[(&str, i32)]) -> UserType {
    let body = UserTypeBody::Enum(constants.iter().map(|(n, v)| (n.to_string(), *v)).collect());
    UserType { name: "Colour".into(), id: None, body }
}

fn old_colour() -> EarlierType {
    let kind = EarlierKind::Enum(vec![("Red".into(), 1)]);
    EarlierType { name: "Colour".into(), flags: 0, id: guid(0x40), kind }
}

#[test]
fn an_enumeration_that_gains_a_constant_changes_the_class_that_declares_it() {
    let declared = Class { types: vec![colour(&[("Red", 1), ("Green", 2)])], ..class("Widget") };
    let mut types = old_widget();
    types.push(old_colour());
    let found = build(&project(vec![declared.clone()]), &[subs(&["A"])], types).unwrap();
    let mut widget = continued_widget(0x9000, &[0x21, 0x20], 5, vec![public("A", 0x6003_0000, 28)]);
    widget.types = vec![UserType { id: Some(guid(0x40)), ..declared.types[0].clone() }];
    let expected = Project { version: (2, 2), ..project(vec![widget]) };
    assert_eq!(found, built(expected, vec![record(&[0x21, 0x20, 0x9000], &[])]));
}

#[test]
fn breaks_are_reported_module_by_module() {
    let first = Class { types: vec![colour(&[("Red", 2)])], ..class("Widget") };
    let mut types = old_widget();
    types.extend([old_interface("Other", 0x50), old_coclass("Other", 0x60), old_colour()]);
    let input = project(vec![first, class("Other")]);
    // The later class lost a member, but the earlier class's enumeration is looked at first.
    let changed = Incompatibility::EnumChanged { name: "Colour".into() };
    assert_eq!(
        build(&input, &[subs(&["A"]), subs(&[])], types.clone()),
        Err(CompatibleError::Compatibility(CompatibilityError::Incompatible(changed)))
    );
    // Within one class the members come before the enumerations and records.
    let missing =
        Incompatibility::MissingMember { owner: "_Widget".into(), member: "A".into(), invoke: InvokeKind::Method };
    assert_eq!(
        build(&input, &[subs(&[]), subs(&["A"])], types),
        Err(CompatibleError::Compatibility(CompatibilityError::Incompatible(missing)))
    );
}

#[test]
fn a_missing_type_is_reported_before_any_member() {
    let missing = Incompatibility::MissingClass { name: "Widget".into() };
    assert_eq!(
        build(&project(vec![]), &[], vec![old_coclass("Widget", 0x10)]),
        Err(CompatibleError::Compatibility(CompatibilityError::Incompatible(missing)))
    );
}

#[test]
fn a_module_enumeration_is_not_compared() {
    let module_types = [colour(&[("Green", 7)])];
    let empty = project(vec![]);
    let input = CompatibilityInput { project: &empty, module_types: &module_types, imported_interface_name: &|_| unreachable!(), code_page: WINDOWS_1252 };
    let earlier = EarlierLibrary { name: "Lib".into(), unmarked: false, types: vec![old_colour()] };
    let found = build_compatible_library(&input, &[], &earlier, &mut guids()).unwrap();
    // The library's one type is more than the project is expected to publish.
    let expected = Project { version: (2, 2), ..project(vec![]) };
    assert_eq!(found, CompatibleBuild { project: expected, records: vec![], calls: None });
}

#[test]
fn a_member_or_field_type_that_cannot_be_found_ends_the_build() {
    let unresolved = Err(CompatibleError::Compatibility(CompatibilityError::UnresolvedReference));
    let widget = project(vec![class("Widget")]);
    for name in ["_Widget", "__Widget"] {
        let mut types = old_widget();
        types.push(old_events(&["E"]));
        for ty in &mut types {
            if let (true, EarlierKind::DispatchInterface(found)) = (ty.name == name, &mut ty.kind) {
                found.broken_reference = true;
            }
        }
        assert_eq!(build(&widget, &[subs(&["A"])], types), unresolved);
    }

    let point = UserType { name: "Point".into(), id: None, body: UserTypeBody::Record(vec![]) };
    let kind = EarlierKind::BrokenRecord(MissingType::Type);
    let old = EarlierType { name: "Point".into(), flags: 0, id: guid(1), kind };
    let declaring = project(vec![Class { types: vec![point], ..class("Widget") }]);
    let mut types = old_widget();
    types.push(old);
    let field = CompatibilityError::UnresolvedFieldType(MissingType::Type);
    assert_eq!(build(&declaring, &[subs(&["A"])], types), Err(CompatibleError::Compatibility(field)));
}
