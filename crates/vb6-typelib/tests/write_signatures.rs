//! Member signatures from declarations.

#[allow(dead_code)]
mod write_support;

use vb6_typelib::write::*;
use write_support::*;

const I4: ProjectType = TypeDesc::Simple(3);
const BSTR: ProjectType = TypeDesc::Simple(8);
const OBJECT: ProjectType = TypeDesc::Simple(9);
const VARIANT: ProjectType = TypeDesc::Simple(12);
const VT_VOID: u16 = 24;

fn ptr(ty: ProjectType) -> ProjectType {
    TypeDesc::Pointer(Box::new(ty))
}

fn array(ty: ProjectType) -> ProjectType {
    TypeDesc::SafeArray(Box::new(ty))
}

fn class_name() -> ProjectType {
    TypeDesc::Named(NamedType::Class("Other".into()))
}

fn by_ref(name: &str, ty: ProjectType) -> Parameter {
    Parameter { name: name.into(), ty, passing: Passing::ByRef, optional: false, default: None, param_array: false }
}

fn by_val(name: &str, ty: ProjectType) -> Parameter {
    Parameter { passing: Passing::ByVal, ..by_ref(name, ty) }
}

fn optional(name: &str, ty: ProjectType, default: Option<Value>) -> Parameter {
    Parameter { optional: true, default, ..by_ref(name, ty) }
}

fn procedure(name: &str, kind: ProcedureKind, params: Vec<Parameter>) -> ProcedureDeclaration {
    let attributes = Attributes::default();
    ProcedureDeclaration { name: name.into(), kind, visibility: Visibility::Public, params, attributes }
}

fn variable(name: &str, ty: ProjectType, with_events: bool) -> VariableDeclaration {
    let visibility = Visibility::Public;
    VariableDeclaration { name: name.into(), visibility, ty, with_events, attributes: Attributes::default() }
}

fn private(name: &str, ty: ProjectType, with_events: bool) -> VariableDeclaration {
    VariableDeclaration { visibility: Visibility::Private, ..variable(name, ty, with_events) }
}

fn signature(name: &str, id: i32, invoke: InvokeKind, params: Vec<(&str, Element<NamedType>)>, slot: u16) -> Member {
    Member {
        kind: FunctionKind::PureVirtual,
        vtable_offset: slot,
        ..member(name, id, invoke, params)
    }
}

fn result(ty: ProjectType) -> Element<NamedType> {
    element(ptr(ty), 0xa)
}

fn procedures(declared: &[ProcedureDeclaration]) -> Vec<Member> {
    member_signatures(&[], declared, &[]).unwrap().procedures.into_iter().map(|p| p.member).collect()
}

#[test]
fn parameters_are_described_by_passing_and_type() {
    let declared = procedure(
        "F",
        ProcedureKind::Function(class_name()),
        vec![
            by_ref("a", I4),
            by_val("b", BSTR),
            by_val("c", class_name()),
            by_ref("d", class_name()),
            by_ref("e", array(class_name())),
            by_ref("f", OBJECT),
            optional("g", I4, None),
            optional("h", BSTR, Some(Value::String("x".into()))),
        ],
    );
    let expected = signature(
        "F",
        0x60030000,
        InvokeKind::Method,
        vec![
            ("a", element(ptr(I4), 3)),
            ("b", element(BSTR, 1)),
            ("c", element(ptr(class_name()), 1)),
            ("d", element(ptr(ptr(class_name())), 3)),
            ("e", element(ptr(array(ptr(class_name()))), 3)),
            ("f", element(ptr(OBJECT), 3)),
            ("g", element(ptr(I4), 0x13)),
            ("h", Element { ty: ptr(BSTR), flags: 0x33, default: Some(Value::String("x".into())) }),
            ("", result(ptr(class_name()))),
        ],
        28,
    );
    assert_eq!(procedures(&[declared]), vec![expected]);
}

#[test]
fn imported_objects_are_pointers_and_other_named_types_are_not() {
    let named = |kind| TypeDesc::Named(NamedType::Imported(imported_type(kind)));
    let host = TypeDesc::Named(NamedType::HostObject);
    let alias = TypeDesc::Named(NamedType::ObjectAlias(imported_type(ImportedKind::Alias { of_variant: false })));
    let record = TypeDesc::Named(NamedType::Record("R".into()));
    let types = [
        (named(ImportedKind::Interface), ptr(named(ImportedKind::Interface))),
        (named(ImportedKind::DispatchInterface), ptr(named(ImportedKind::DispatchInterface))),
        (named(ImportedKind::Enum), named(ImportedKind::Enum)),
        (host.clone(), ptr(host)),
        (alias.clone(), alias),
        (record.clone(), record),
    ];
    for (declared, described) in types {
        let sub = procedure("S", ProcedureKind::Sub, vec![by_val("a", declared)]);
        let expected = signature("S", 0x60030000, InvokeKind::Method, vec![("a", element(described, 1))], 28);
        assert_eq!(procedures(&[sub]), vec![expected]);
    }
}

#[test]
fn the_optional_count_is_of_trailing_variants_without_a_default() {
    let of_variant = TypeDesc::Named(NamedType::Imported(imported_type(ImportedKind::Alias { of_variant: true })));
    let count = |params: Vec<Parameter>| procedures(&[procedure("S", ProcedureKind::Sub, params)])[0].optional_params;
    let variant = |name| optional(name, VARIANT, None);
    assert_eq!(count(vec![by_ref("a", VARIANT)]), 0);
    assert_eq!(count(vec![variant("a"), variant("b")]), 2);
    assert_eq!(count(vec![variant("a"), optional("b", of_variant, None)]), 2);
    assert_eq!(count(vec![variant("a"), optional("b", I4, None), variant("c")]), 1);
    assert_eq!(count(vec![variant("a"), optional("b", VARIANT, Some(Value::Integer(2, 1)))]), 0);
    assert_eq!(count(vec![variant("a"), by_val("value", I4)]), 1);
    let rest = Parameter { param_array: true, ..by_ref("r", array(VARIANT)) };
    assert_eq!(count(vec![variant("a"), rest.clone()]), -1);
    let sub = procedure("S", ProcedureKind::Sub, vec![rest]);
    let expected = Member {
        optional_params: -1,
        ..signature("S", 0x60030000, InvokeKind::Method, vec![("r", element(ptr(array(VARIANT)), 3))], 28)
    };
    assert_eq!(procedures(&[sub]), vec![expected]);
}

#[test]
fn a_param_array_must_hold_variants_and_parameters_are_limited() {
    let rest = Parameter { param_array: true, ..by_ref("r", array(I4)) };
    let bad = procedure("S", ProcedureKind::Sub, vec![rest]);
    assert_eq!(member_signatures(&[], &[bad], &[]), Err(SignatureError::ParamArrayNotVariant("S".into())));
    let many = |n: usize| procedure("T", ProcedureKind::Sub, (0..n).map(|i| by_val(&format!("p{i}"), I4)).collect());
    assert_eq!(procedures(&[many(59)])[0].params.len(), 59);
    assert_eq!(member_signatures(&[], &[many(60)], &[]), Err(SignatureError::TooManyParameters("T".into())));
}

#[test]
fn properties_are_numbered_first_from_the_last_and_every_procedure_takes_a_number() {
    let hidden = |visibility, name| ProcedureDeclaration { visibility, ..procedure(name, ProcedureKind::Sub, vec![]) };
    let declared = [
        procedure("A", ProcedureKind::PropertyGet(I4), vec![]),
        hidden(Visibility::Private, "P"),
        procedure("B", ProcedureKind::PropertySet, vec![by_ref("v", OBJECT)]),
        procedure("a", ProcedureKind::PropertyLet, vec![by_val("v", I4)]),
        hidden(Visibility::Friend, "Q"),
        procedure("M", ProcedureKind::Sub, vec![]),
    ];
    let signatures = member_signatures(&[], &declared, &[]).unwrap();
    let got: Vec<(bool, i32, u16)> =
        signatures.procedures.iter().map(|p| (p.public, p.member.id, p.member.vtable_offset)).collect();
    assert_eq!(
        got,
        vec![
            (true, 0x68030001, 28),
            (false, 0x60030002, 0),
            (true, 0x68030000, 32),
            (true, 0x68030001, 36),
            (false, 0x60030003, 0),
            (true, 0x60030004, 40),
        ]
    );
    assert_eq!(
        signatures.procedures[0].member,
        signature("A", 0x68030001, InvokeKind::PropertyGet, vec![("", result(I4))], 28)
    );
    assert_eq!(
        signatures.procedures[2].member,
        signature("B", 0x68030000, InvokeKind::PropertySet, vec![("v", element(ptr(OBJECT), 3))], 32)
    );
}

#[test]
fn attributes_give_ids_flags_and_help() {
    let with = |name: &str, kind, member_id| {
        let mut declared = procedure(name, kind, vec![]);
        declared.attributes.member_id = member_id;
        declared
    };
    let mut item = with("Item", ProcedureKind::PropertyGet(I4), Some(0));
    item.attributes.member_flags = 0xffff;
    item.attributes.description = Some("The item".into());
    item.attributes.help_context = 7;
    let declared = [
        item,
        with("Item", ProcedureKind::PropertyLet, Some(5)),
        with("Item", ProcedureKind::PropertySet, None),
        with("NewEnum", ProcedureKind::Function(I4), Some(-4)),
        with("M", ProcedureKind::Sub, None),
    ];
    let signatures = procedures(&declared);
    assert_eq!(signatures.iter().map(|m| m.id).collect::<Vec<_>>(), vec![0, 5, 5, -4, 0x60030000]);
    assert_eq!(
        signatures[0],
        Member {
            flags: 0x167c,
            doc_string: Some("The item".into()),
            help_context: 7,
            ..signature("Item", 0, InvokeKind::PropertyGet, vec![("", result(I4))], 28)
        }
    );
}

#[test]
fn variables_take_slots_in_declaration_order_and_are_numbered_by_list() {
    let mut given = variable("g", I4, false);
    given.attributes.member_id = Some(9);
    let declared = [
        variable("w", class_name(), true),
        variable("a", I4, false),
        given,
        variable("v", VARIANT, false),
        variable("o", class_name(), false),
        variable("s", BSTR, false),
    ];
    let sub = procedure("S", ProcedureKind::Sub, vec![]);
    let signatures = member_signatures(&declared, &[sub], &[]).unwrap();
    let getter = |name: &str, id, ty, slot| PublicVariable {
        getter: signature(name, id, InvokeKind::PropertyGet, vec![("", result(ty))], slot),
    };
    assert_eq!(signatures.with_events_variables, vec![getter("w", 0x40030004, ptr(class_name()), 28)]);
    assert_eq!(
        signatures.variables,
        vec![
            getter("a", 0x40030000, I4, 40),
            getter("g", 9, I4, 48),
            getter("v", 0x40030001, VARIANT, 56),
            getter("o", 0x40030002, ptr(class_name()), 68),
            getter("s", 0x40030003, BSTR, 80),
        ]
    );
    assert_eq!(signatures.procedures[0].member.vtable_offset, 88);
}

#[test]
fn events_are_numbered_from_one() {
    let event = |name: &str, params| EventDeclaration { name: name.into(), params, attributes: Attributes::default() };
    let signatures =
        member_signatures(&[], &[], &[event("A", vec![by_val("x", I4)]), event("B", vec![])]).unwrap();
    let expected = |name: &str, id, params| Member {
        kind: FunctionKind::Dispatch,
        vtable_offset: 0,
        ..signature(name, id, InvokeKind::Method, params, 0)
    };
    assert_eq!(signatures.events, vec![expected("A", 1, vec![("x", element(I4, 1))]), expected("B", 2, vec![])]);
}

#[test]
fn a_function_is_published_without_a_name_for_its_result() {
    let function = procedure("F", ProcedureKind::Function(I4), vec![by_val("x", I4)]);
    let mut c = class("C");
    c.procedures = member_signatures(&[], &[function], &[]).unwrap().procedures;
    let calls = build_library(&project(vec![c]), &mut || guid(1)).unwrap().unwrap();
    let names: Vec<Vec<String>> = on_type(&calls, 0)
        .into_iter()
        .filter_map(|call| match call {
            TypeCall::SetFunctionNames { names, .. } => Some(names),
            _ => None,
        })
        .collect();
    assert_eq!(names, vec![vec!["F".to_string(), "x".to_string(), String::new()]]);
}

fn earlier(member: Member) -> EarlierMember {
    EarlierMember { member, explicit_id: false }
}

fn old_method(name: &str, id: i32, slot: u16) -> EarlierMember {
    earlier(signature(name, id, InvokeKind::Method, vec![], slot))
}

fn old_get(name: &str, id: i32, slot: u16) -> EarlierMember {
    earlier(signature(name, id, InvokeKind::PropertyGet, vec![("", result(I4))], slot))
}

fn old_let(name: &str, id: i32, slot: u16) -> EarlierMember {
    earlier(signature(name, id, InvokeKind::PropertyLet, vec![("v", element(I4, 1))], slot))
}

/// An event as the events interface of a library records it: it returns nothing.
fn old_event(name: &str, id: i32) -> EarlierMember {
    let result = element(TypeDesc::Simple(VT_VOID), 0);
    earlier(Member { kind: FunctionKind::Dispatch, result, ..signature(name, id, InvokeKind::Method, vec![], 0) })
}

fn event(name: &str, member_id: Option<i32>) -> EventDeclaration {
    let attributes = Attributes { member_id, ..Attributes::default() };
    EventDeclaration { name: name.into(), params: vec![], attributes }
}

fn published_event(name: &str, id: i32) -> Member {
    Member { kind: FunctionKind::Dispatch, ..signature(name, id, InvokeKind::Method, vec![], 0) }
}

fn sub(name: &str) -> ProcedureDeclaration {
    procedure(name, ProcedureKind::Sub, vec![])
}

fn published_sub(name: &str, id: i32, slot: u16) -> Procedure {
    Procedure { public: true, member: signature(name, id, InvokeKind::Method, vec![], slot) }
}

fn published_variable(name: &str, id: i32, slot: u16) -> PublicVariable {
    PublicVariable { getter: signature(name, id, InvokeKind::PropertyGet, vec![("", result(I4))], slot) }
}

fn continued(
    variables: &[VariableDeclaration],
    declared: &[ProcedureDeclaration],
    events: &[EventDeclaration],
    old: &EarlierMembers,
) -> Result<ContinuedSignatures, ContinueError> {
    continued_signatures("_C", "__C", variables, declared, events, old, encoding_rs::WINDOWS_1252, &|a, b| a == b)
}

fn members(interface_size: u16, interface: Vec<EarlierMember>) -> EarlierMembers {
    EarlierMembers { interface_size, interface, events: vec![] }
}

#[test]
fn new_methods_follow_the_kept_ids_and_the_earlier_table() {
    let old = members(48, vec![old_method("A", 0x60030002, 28)]);
    let mut hidden = sub("H");
    hidden.visibility = Visibility::Friend;
    let found = continued(&[], &[sub("B"), sub("a"), hidden, sub("C")], &[], &old).unwrap();
    let friend = Procedure {
        public: false,
        member: signature("H", 0x60030004, InvokeKind::Method, vec![], 0),
    };
    assert_eq!(
        found,
        ContinuedSignatures {
            signatures: Signatures {
                procedures: vec![
                    published_sub("B", 0x60030003, 48),
                    published_sub("a", 0x60030002, 28),
                    friend,
                    published_sub("C", 0x60030005, 52),
                ],
                ..Signatures::default()
            },
            interface_grown: true,
            events_grown: false,
        }
    );
}

#[test]
fn an_unchanged_class_keeps_everything() {
    let old = members(36, vec![old_method("B", 0x60030001, 32), old_method("A", 0x60030000, 28)]);
    let found = continued(&[], &[sub("A"), sub("B")], &[], &old).unwrap();
    assert_eq!(
        found,
        ContinuedSignatures {
            signatures: Signatures {
                procedures: vec![published_sub("A", 0x60030000, 28), published_sub("B", 0x60030001, 32)],
                ..Signatures::default()
            },
            interface_grown: false,
            events_grown: false,
        }
    );
}

#[test]
fn new_variables_are_numbered_and_placed_before_new_procedures() {
    let old = members(
        40,
        vec![old_get("V", 0x40030000, 28), old_let("V", 0x40030000, 32), old_method("A", 0x60030005, 36)],
    );
    let variables =
        [variable("E", I4, true), variable("W", I4, false), variable("V", I4, false), variable("X", I4, false)];
    let found = continued(&variables, &[sub("N"), sub("A")], &[], &old).unwrap();
    assert_eq!(
        found,
        ContinuedSignatures {
            signatures: Signatures {
                variables: vec![
                    published_variable("W", 0x40030006, 48),
                    published_variable("V", 0x40030000, 28),
                    published_variable("X", 0x40030007, 56),
                ],
                with_events_variables: vec![published_variable("E", 0x40030008, 40)],
                procedures: vec![published_sub("N", 0x60030006, 64), published_sub("A", 0x60030005, 36)],
                events: vec![],
            },
            interface_grown: true,
            events_grown: false,
        }
    );
}

#[test]
fn a_new_accessor_shares_the_id_its_property_keeps() {
    let old = members(32, vec![old_get("P", 0x68030001, 28)]);
    let declared = [
        procedure("P", ProcedureKind::PropertyLet, vec![by_val("v", I4)]),
        procedure("p", ProcedureKind::PropertyGet(I4), vec![]),
        procedure("Q", ProcedureKind::PropertyGet(I4), vec![]),
        sub("M"),
    ];
    let found = continued(&[], &declared, &[], &old).unwrap();
    let public = |member| Procedure { public: true, member };
    assert_eq!(
        found.signatures,
        Signatures {
            procedures: vec![
                public(signature("P", 0x68030001, InvokeKind::PropertyLet, vec![("v", element(I4, 1))], 32)),
                public(signature("p", 0x68030001, InvokeKind::PropertyGet, vec![("", result(I4))], 28)),
                public(signature("Q", 0x68030002, InvokeKind::PropertyGet, vec![("", result(I4))], 36)),
                published_sub("M", 0x60030003, 40),
            ],
            ..Signatures::default()
        }
    );
    assert!(found.interface_grown);
}

#[test]
fn given_ids_do_not_raise_the_numbering() {
    let mut given = old_method("A", 0x60030009, 28);
    given.explicit_id = true;
    let mut a = sub("A");
    a.attributes.member_id = Some(0x60030009);
    let found = continued(&[], &[a, sub("B")], &[], &members(32, vec![given])).unwrap();
    assert_eq!(
        found.signatures.procedures,
        vec![published_sub("A", 0x60030009, 28), published_sub("B", 0x60030000, 32)]
    );
}

#[test]
fn new_events_follow_the_highest_kept_one() {
    let old = EarlierMembers { events: vec![old_event("E", 3)], ..members(28, vec![]) };
    let events = [event("N", None), event("e", None), event("M", None)];
    let found = continued(&[], &[], &events, &old).unwrap();
    assert_eq!(
        found,
        ContinuedSignatures {
            signatures: Signatures {
                events: vec![published_event("N", 4), published_event("e", 3), published_event("M", 5)],
                ..Signatures::default()
            },
            interface_grown: false,
            events_grown: true,
        }
    );
}

#[test]
fn an_event_keeps_a_given_id_unless_it_stands_for_none() {
    let events = [event("A", None), event("B", Some(7)), event("C", Some(0x1000_0004)), event("D", Some(-4))];
    let found = member_signatures(&[], &[], &events).unwrap();
    assert_eq!(
        found.events,
        vec![published_event("A", 1), published_event("B", 7), published_event("C", 2), published_event("D", -4)]
    );
}

#[test]
fn a_member_that_cannot_be_continued_ends_the_numbering() {
    let found = continued(&[], &[sub("B")], &[], &members(32, vec![old_method("A", 0x60030000, 28)]));
    let missing = Incompatibility::MissingMember {
        owner: "_C".into(),
        member: "A".into(),
        invoke: InvokeKind::Method,
    };
    assert_eq!(found, Err(ContinueError::Compatibility(CompatibilityError::Incompatible(missing))));

    let old = EarlierMembers { events: vec![old_event("E", 1)], ..members(28, vec![]) };
    let missing =
        Incompatibility::MissingMember { owner: "__C".into(), member: "E".into(), invoke: InvokeKind::Method };
    assert_eq!(
        continued(&[], &[], &[], &old),
        Err(ContinueError::Compatibility(CompatibilityError::Incompatible(missing)))
    );
}

#[test]
fn a_signature_that_cannot_be_published_is_reported_before_matching() {
    let many = procedure("F", ProcedureKind::Sub, (0..60).map(|n| by_ref(&n.to_string(), I4)).collect());
    let old = members(32, vec![old_method("A", 0x60030000, 28)]);
    assert_eq!(
        continued(&[], &[many], &[], &old),
        Err(ContinueError::Signature(SignatureError::TooManyParameters("F".into())))
    );
}

#[test]
fn private_variables_take_numbers_but_no_slots() {
    let mut given = private("g", I4, false);
    given.attributes.member_id = Some(9);
    let declared = [
        private("p", I4, false),
        private("w", class_name(), true),
        variable("a", I4, false),
        given,
        private("q", VARIANT, false),
        variable("x", class_name(), true),
        variable("b", BSTR, false),
        private("r", I4, false),
    ];
    let signatures = member_signatures(&declared, &[sub("S")], &[]).unwrap();
    assert_eq!(
        signatures.variables,
        vec![
            published_variable("a", 0x40030001, 28),
            PublicVariable {
                getter: signature("b", 0x40030003, InvokeKind::PropertyGet, vec![("", result(BSTR))], 48),
            },
        ]
    );
    // The `WithEvents` numbers follow those of all five ordinary variables without a given id.
    assert_eq!(
        signatures.with_events_variables,
        vec![PublicVariable {
            getter: signature("x", 0x40030006, InvokeKind::PropertyGet, vec![("", result(ptr(class_name())))], 36),
        }]
    );
    assert_eq!(signatures.procedures, vec![published_sub("S", 0x60030000, 56)]);
}

#[test]
fn a_continued_class_counts_private_variables_among_the_new_ones() {
    let old = members(36, vec![old_get("a", 0x40030001, 28), old_let("a", 0x40030001, 32)]);
    let declared = [
        private("p", I4, false),
        variable("a", I4, false),
        private("q", I4, false),
        variable("b", I4, false),
    ];
    let found = continued(&declared, &[], &[], &old).unwrap();
    // New numbers follow the highest kept one, in declaration order.
    assert_eq!(
        found.signatures.variables,
        vec![published_variable("a", 0x40030001, 28), published_variable("b", 0x40030004, 36)]
    );
    assert_eq!(found.signatures.with_events_variables, vec![]);
    assert!(found.interface_grown);
    assert!(!found.events_grown);
}
