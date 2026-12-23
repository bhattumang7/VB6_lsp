//! The operations that create a project's type library.

#[path = "write_support/mod.rs"]
mod support;

use support::*;
use vb6_typelib::write::*;

fn build(project: &Project) -> Result<Option<Vec<LibraryCall>>, BuildError> {
    let mut next = 0;
    build_library(project, &mut || {
        next += 1;
        guid(0x900 + next)
    })
}

fn built(project: &Project) -> Vec<LibraryCall> {
    build(project).unwrap().unwrap()
}

#[test]
fn a_project_with_only_private_classes_has_no_library() {
    let mut hidden = class("Hidden");
    hidden.kind = class_kind(Instancing::Private);
    hidden.compatibility = Some(Compatibility { position: 3, old_interface_ids: vec![guid(1)] });
    assert_eq!(build(&project(vec![hidden])), Ok(None));
    assert_eq!(build(&project(vec![])), Ok(None));
}

#[test]
fn a_public_class_without_members() {
    let mut expected = library_head();
    expected.extend(class_head("Thing", 0));
    expected.extend(class_body(0));
    expected.push(LibraryCall::Save);
    assert_eq!(built(&project(vec![class("Thing")])), expected);
}

#[test]
fn optional_library_attributes_and_control_flag() {
    let mut p = project(vec![class("Thing")]);
    p.doc_string = Some("About".into());
    p.help_file = Some("a.hlp".into());
    p.help_context = 7;
    p.library_flags = 4;
    p.control_project = true;
    assert_eq!(
        built(&p)[..9],
        [
            LibraryCall::SetCustomData(tool_data(), 9782),
            LibraryCall::SetLocale(0),
            LibraryCall::SetName("Lib".into()),
            LibraryCall::SetDocString("About".into()),
            LibraryCall::SetHelpContext(7),
            LibraryCall::SetHelpFile("a.hlp".into()),
            LibraryCall::SetVersion(2, 1),
            LibraryCall::SetGuid(guid(0x11)),
            LibraryCall::SetLibraryFlags(6),
        ]
    );
}

fn created(calls: &[LibraryCall]) -> Vec<(String, Kind)> {
    calls
        .iter()
        .filter_map(|c| match c {
            LibraryCall::CreateType { name, kind } => Some((name.clone(), *kind)),
            _ => None,
        })
        .collect()
}

fn names(calls: &[LibraryCall]) -> Vec<String> {
    created(calls).into_iter().map(|c| c.0).collect()
}

fn kept(name: &str, position: u32, old: Vec<Guid>) -> Class {
    let mut c = class(name);
    c.compatibility = Some(Compatibility { position, old_interface_ids: old });
    c
}

#[test]
fn compatible_classes_keep_their_order_and_old_interface_ids() {
    let p = project(vec![class("New"), kept("Second", 4, vec![]), kept("First", 0, vec![guid(7), guid(8)])]);
    let calls = built(&p);
    assert_eq!(
        names(&calls),
        ["_First", "First", "_First___v0", "_First___v1", "_Second", "Second", "_New", "New"]
    );
    assert_eq!(
        on_type(&calls, 3),
        vec![
            TypeCall::SetGuid(guid(8)),
            TypeCall::SetVersion(1, 1),
            TypeCall::SetTypeFlags(0x10),
            TypeCall::SetAlias(TypeDesc::Named(TypeRef::Local(0))),
        ]
    );
}

#[test]
fn a_position_taken_by_an_earlier_class_is_passed_over() {
    // With one position per class the next one is free for another class.
    let mut p = project(vec![kept("B", 1, vec![]), kept("A", 0, vec![])]);
    p.single_position_per_class = true;
    assert_eq!(names(&built(&p)), ["_A", "A", "_B", "B"]);
}

/// Index, invoke kind, vtable offset, parameters and names of one added function.
type Added = (usize, InvokeKind, u16, Vec<Element<TypeRef>>, Vec<String>);

fn function(calls: &[LibraryCall], ty: usize) -> Vec<Added> {
    let calls = on_type(calls, ty);
    let mut out = Vec::new();
    for pair in calls.windows(2) {
        if let [TypeCall::AddFunction { index, function }, TypeCall::SetFunctionNames { names, .. }] = pair {
            out.push((*index, function.invoke, function.vtable_offset, function.params.clone(), names.clone()));
        }
    }
    out
}

fn param(ty: LibraryType, flags: u16) -> Element<TypeRef> {
    Element { ty, flags, default: None }
}

fn pointer<R>(ty: TypeDesc<R>) -> TypeDesc<R> {
    TypeDesc::Pointer(Box::new(ty))
}

fn simple<R>(vt: u16) -> TypeDesc<R> {
    TypeDesc::Simple(vt)
}

/// The accessors published for a variable of type `ty`, without the getter, which has the slot
/// at 28.
fn setters(ty: ProjectType, with_events: bool) -> Vec<(InvokeKind, u16, LibraryType)> {
    let mut c = class("Thing");
    let v = variable("X", ty);
    if with_events {
        c.with_events_variables.push(v);
    } else {
        c.variables.push(v);
    }
    c.types = vec![enum_type("E", &[]), record_type("R", vec![])];
    let found = function(&built(&project(vec![c])), 0);
    assert_eq!(found[0].1, InvokeKind::PropertyGet);
    assert_eq!(found[0].4, ["X", "X"]);
    found[1..]
        .iter()
        .enumerate()
        .map(|(i, f)| {
            assert_eq!((f.0, &f.4), (i + 1, &vec!["X".to_string()]));
            assert_eq!(f.3[0].flags, 1);
            (f.1, f.2, f.3[0].ty.clone())
        })
        .collect()
}

#[test]
fn public_variables_get_the_accessors_their_type_allows() {
    use InvokeKind::{PropertyLet as Let, PropertySet as Set};
    let long = || simple(3);
    let variant = || pointer(simple(12));
    let class_ref = || pointer(TypeDesc::Named(TypeRef::Local(0)));
    let thing = || pointer(TypeDesc::Named(NamedType::Class("Thing".into())));
    let color = || TypeDesc::Named(NamedType::Enum("E".into()));
    let record = || TypeDesc::Named(NamedType::Record("R".into()));
    let color_ref = TypeDesc::Named(TypeRef::Local(2));
    let record_ref = TypeDesc::Named(TypeRef::Local(3));
    for with_events in [false, true] {
        assert_eq!(setters(simple(3), with_events), [(Let, 32, long())]);
        assert_eq!(setters(simple(9), with_events), [(Set, 36, simple(9))]);
        assert_eq!(setters(simple(12), with_events), [(Let, 32, variant()), (Set, 36, variant())]);
        assert_eq!(setters(thing(), with_events), [(Set, 36, class_ref())]);
    }
    assert_eq!(setters(color(), false), [(Let, 32, color_ref.clone())]);
    assert_eq!(setters(record(), false), [(Let, 32, record_ref)]);
    // `WithEvents` variables get no `Let` for any named type.
    assert_eq!(setters(color(), true), []);
    assert_eq!(setters(record(), true), []);
}

#[test]
fn imported_aliases_of_variant_and_imported_objects() {
    let imported = |kind| TypeDesc::Named(NamedType::Imported(imported_type(kind)));
    let out = |kind| TypeDesc::Named(TypeRef::Imported(imported_type(kind)));
    let alias = ImportedKind::Alias { of_variant: true };
    assert_eq!(
        setters(imported(alias), false),
        [(InvokeKind::PropertyLet, 32, pointer(out(alias))), (InvokeKind::PropertySet, 36, pointer(out(alias)))]
    );
    for kind in [ImportedKind::Interface, ImportedKind::DispatchInterface] {
        assert_eq!(setters(imported(kind), false), [(InvokeKind::PropertySet, 36, out(kind))]);
    }
    let plain = ImportedKind::Alias { of_variant: false };
    assert_eq!(setters(imported(plain), false), [(InvokeKind::PropertyLet, 32, out(plain))]);
}

#[test]
fn a_getter_must_end_in_a_pointer() {
    let mut c = class("Thing");
    let mut v = variable("X", TypeDesc::Simple(3));
    v.getter.params[0].1.ty = TypeDesc::Simple(3);
    c.variables.push(v.clone());
    assert_eq!(build(&project(vec![c.clone()])), Err(BuildError::BadGetter("X".into())));
    c.variables[0].getter.params.clear();
    assert_eq!(build(&project(vec![c])), Err(BuildError::BadGetter("X".into())));
}

#[test]
fn public_procedures_are_published_with_their_documentation() {
    let mut c = class("Thing");
    let mut run = member("Run", 0x60030000, InvokeKind::Method, vec![("a", param_in(TypeDesc::Simple(3)))]);
    run.doc_string = Some("Runs".into());
    run.help_context = 9;
    let hidden = member("Hidden", 1, InvokeKind::Method, vec![]);
    let put = member(
        "P",
        2,
        InvokeKind::PropertyLet,
        vec![("i", param_in(TypeDesc::Simple(3))), ("v", param_in(TypeDesc::Simple(8)))],
    );
    c.procedures = vec![
        Procedure { public: true, member: run },
        Procedure { public: false, member: hidden },
        Procedure { public: true, member: put },
    ];
    let calls = on_type(&built(&project(vec![c])), 0);
    let first = |id, invoke, params| Function {
        id,
        kind: FunctionKind::PureVirtual,
        invoke,
        calling_convention: 4,
        params,
        optional_params: 0,
        vtable_offset: 28,
        result: param(TypeDesc::Simple(25), 0),
        flags: 0,
    };
    let long = param(TypeDesc::Simple(3), 1);
    let start = calls.iter().position(|c| matches!(c, TypeCall::AddFunction { .. })).unwrap();
    assert_eq!(
        calls[start..],
        [
            TypeCall::AddFunction { index: 0, function: first(0x60030000, InvokeKind::Method, vec![long.clone()]) },
            TypeCall::SetFunctionNames { index: 0, names: vec!["Run".into(), "a".into()] },
            TypeCall::SetFunctionDocString { index: 0, text: "Runs".into() },
            TypeCall::SetFunctionHelpContext { index: 0, context: 9 },
            TypeCall::AddFunction {
                index: 1,
                function: first(2, InvokeKind::PropertyLet, vec![long, param(TypeDesc::Simple(8), 1)]),
            },
            TypeCall::SetFunctionNames { index: 1, names: vec!["P".into(), "i".into()] },
            TypeCall::LayOut,
        ]
    );
}

/// The names each function of a class with these procedures is published with.
fn published(procedures: Vec<(bool, Member)>) -> Vec<(InvokeKind, Vec<String>)> {
    let mut c = class("Thing");
    c.procedures = procedures.into_iter().map(|(public, member)| Procedure { public, member }).collect();
    let calls = built(&project(vec![c]));
    function(&calls, 0).into_iter().map(|added| (added.1, added.4)).collect()
}

/// An accessor of the property `P`, with index parameters and then the value or result.
fn accessor(invoke: InvokeKind, index: &[&str], last: &str) -> Member {
    let mut params: Vec<(&str, Element<NamedType>)> =
        index.iter().map(|name| (*name, param_in(TypeDesc::Simple(3)))).collect();
    let flags = if invoke == InvokeKind::PropertyGet { 0xa } else { 1 };
    params.push((last, Element { ty: TypeDesc::Simple(3), flags, default: None }));
    member("P", 2, invoke, params)
}

fn strings(names: &[&str]) -> Vec<String> {
    names.iter().map(|name| name.to_string()).collect()
}

#[test]
fn the_accessors_after_a_get_take_its_names() {
    use InvokeKind::{PropertyGet as Get, PropertyLet as Let, PropertySet as Set};
    let found = published(vec![
        (true, accessor(Get, &["a", "b"], "")),
        (true, accessor(Let, &["c", "d"], "v")),
        (true, accessor(Set, &["e", "f"], "w")),
    ]);
    assert_eq!(
        found,
        [(Get, strings(&["P", "a", "b", ""])), (Let, strings(&["P", "a", "b"])), (Set, strings(&["P", "a", "b"]))]
    );
}

#[test]
fn a_get_after_an_assigning_accessor_names_its_result_after_the_value() {
    use InvokeKind::{PropertyGet as Get, PropertyLet as Let, PropertySet as Set};
    let found = published(vec![
        (true, accessor(Set, &["a"], "w")),
        (true, accessor(Get, &["b"], "")),
        (true, accessor(Let, &["c"], "v")),
    ]);
    assert_eq!(found, [(Set, strings(&["P", "a"])), (Get, strings(&["P", "a", "w"])), (Let, strings(&["P", "a"]))]);
}

#[test]
fn a_hidden_first_accessor_that_names_alike_changes_nothing() {
    use InvokeKind::{PropertyGet as Get, PropertyLet as Let};
    let same = published(vec![(false, accessor(Get, &["a"], "")), (true, accessor(Let, &["a"], "v"))]);
    assert_eq!(same, [(Let, strings(&["P", "a"]))]);
}

#[test]
fn a_hidden_first_accessor_that_names_otherwise_is_not_implemented() {
    use InvokeKind::{PropertyGet as Get, PropertyLet as Let};
    let mut c = class("Thing");
    c.procedures = vec![
        Procedure { public: false, member: accessor(Get, &["a"], "") },
        Procedure { public: true, member: accessor(Let, &["b"], "v") },
    ];
    let refused = build(&project(vec![c]));
    assert_eq!(refused, Err(BuildError::HiddenAccessorNames("P".into())));
}

#[test]
fn a_procedure_with_the_id_of_a_variable_is_not_implemented() {
    let mut c = class("Thing");
    let v = variable("X", TypeDesc::Simple(3));
    let id = v.getter.id;
    c.variables.push(v);
    c.procedures = vec![Procedure { public: true, member: member("Run", id, InvokeKind::Method, vec![]) }];
    assert_eq!(build(&project(vec![c])), Err(BuildError::VariableId("Run".into())));
}

#[test]
fn base_members_are_inserted_ahead_of_the_class_members() {
    let base = |name: &str, kind, flags, dual, root, bases| BaseInterface {
        is_dispatch_root: root,
        dual,
        members: vec![{
            let mut m = member(name, 1, InvokeKind::Method, vec![]);
            m.kind = kind;
            m.flags = flags;
            m
        }],
        bases,
    };
    use FunctionKind::{Dispatch, PureVirtual};
    let below = base("Never", PureVirtual, 0, false, false, vec![]);
    let root = base("Root", PureVirtual, 0, false, true, vec![below]);
    let restricted = base("Restricted", PureVirtual, 1, false, false, vec![root]);
    let disp = base("Disp", Dispatch, 0, false, false, vec![]);
    let dual = base("Dual", Dispatch, 0, true, false, vec![restricted]);
    let mut c = class("Thing");
    c.procedures = vec![Procedure { public: true, member: member("Own", 2, InvokeKind::Method, vec![]) }];
    c.bases = vec![dual, disp];
    let inserted = |c: &Class| {
        function(&built(&project(vec![c.clone()])), 0).into_iter().map(|f| (f.0, f.4[0].clone())).collect::<Vec<_>>()
    };
    assert_eq!(inserted(&c), [(0, "Own".to_string())]);
    c.repeat_base_members = true;
    assert_eq!(
        inserted(&c),
        [(0, "Own".to_string()), (0, "Dual".to_string()), (0, "Root".to_string())]
    );
}

#[test]
fn events_get_a_hidden_dispatch_interface() {
    let mut c = class("Thing");
    let mut changed = member(
        "Changed",
        1,
        InvokeKind::Method,
        vec![("locale", element(TypeDesc::Simple(3), 5)), ("v", param_in(TypeDesc::Simple(3)))],
    );
    changed.doc_string = Some("Doc".into());
    let asked = member(
        "Asked",
        2,
        InvokeKind::Method,
        vec![("answer", element(pointer(TypeDesc::Simple(11)), 0xa))],
    );
    c.events = Some(EventSet { id: guid(0x300), events: vec![changed, asked] });
    let calls = built(&project(vec![c.clone()]));

    let event = |id, params, result| Function {
        id,
        kind: FunctionKind::Dispatch,
        invoke: InvokeKind::Method,
        calling_convention: 4,
        params,
        optional_params: 0,
        vtable_offset: 28,
        result,
        flags: 0,
    };
    assert_eq!(created(&calls)[2], ("__Thing".to_string(), Kind::DispatchInterface));
    assert_eq!(
        on_type(&calls, 2),
        vec![
            TypeCall::SetTypeFlags(0x90),
            TypeCall::SetGuid(guid(0x300)),
            TypeCall::SetHelpContext(0),
            TypeCall::SetVersion(1, 0),
            TypeCall::AddImplementedType { index: 0, ty: TypeRef::Dispatch },
            TypeCall::AddFunction {
                index: 0,
                function: event(1, vec![param(TypeDesc::Simple(3), 1)], param(TypeDesc::Simple(24), 0)),
            },
            TypeCall::SetFunctionNames { index: 0, names: vec!["Changed".into(), "v".into()] },
            TypeCall::SetFunctionDocString { index: 0, text: "Doc".into() },
            TypeCall::AddFunction { index: 1, function: event(2, vec![], param(TypeDesc::Simple(11), 0xa)) },
            TypeCall::SetFunctionNames { index: 1, names: vec!["Asked".into()] },
            TypeCall::LayOut,
        ]
    );
    assert_eq!(
        on_type(&calls, 1)[4..],
        [
            TypeCall::AddImplementedType { index: 0, ty: TypeRef::Local(0) },
            TypeCall::SetImplementedTypeFlags { index: 0, flags: 1 },
            TypeCall::AddImplementedType { index: 1, ty: TypeRef::Local(2) },
            TypeCall::SetImplementedTypeFlags { index: 1, flags: 3 },
            TypeCall::LayOut,
        ]
    );
    c.events = Some(EventSet { id: guid(0x300), events: vec![] });
    assert_eq!(names(&built(&project(vec![c]))), ["_Thing", "Thing"]);
}

#[test]
fn implemented_interfaces_follow_the_default_one() {
    let mut a = class("A");
    a.implements = vec![NamedType::Class("B".into()), NamedType::Imported(imported_type(ImportedKind::Interface))];
    let calls = built(&project(vec![a.clone(), class("B")]));
    assert_eq!(
        on_type(&calls, 1)[4..],
        [
            TypeCall::AddImplementedType { index: 0, ty: TypeRef::Local(0) },
            TypeCall::SetImplementedTypeFlags { index: 0, flags: 1 },
            TypeCall::AddImplementedType { index: 1, ty: TypeRef::Local(2) },
            TypeCall::SetImplementedTypeFlags { index: 1, flags: 0 },
            TypeCall::AddImplementedType {
                index: 2,
                ty: TypeRef::Imported(imported_type(ImportedKind::Interface))
            },
            TypeCall::SetImplementedTypeFlags { index: 2, flags: 0 },
            TypeCall::LayOut,
        ]
    );
    assert_eq!(build(&project(vec![a])), Err(BuildError::UnknownType("B".into())));
}

#[test]
fn enums_and_records_of_each_class() {
    let mut a = class("A");
    a.doc_string = Some("Doc".into());
    a.help_context = 4;
    let mut rec = record_type("R", vec![("f", TypeDesc::Simple(3)), ("e", TypeDesc::Named(NamedType::Enum("E".into())))]);
    rec.id = Some(guid(0x400));
    a.types = vec![rec, enum_type("E", &[("One", 1), ("Neg", -2)])];
    let mut b = class("B");
    b.types = vec![enum_type("F", &[])];
    let calls = built(&project(vec![a.clone(), b]));
    assert_eq!(
        created(&calls)[4..],
        [("E".to_string(), Kind::Enum), ("R".to_string(), Kind::Record), ("F".to_string(), Kind::Enum)]
    );
    let constant = |v| Variable::Constant { value: Value::Integer(3, v) };
    assert_eq!(
        on_type(&calls, 4),
        vec![
            TypeCall::SetGuid(guid(0x901)),
            TypeCall::SetDocString("Doc".into()),
            TypeCall::SetHelpContext(4),
            TypeCall::SetVersion(1, 0),
            TypeCall::AddVariable { index: 0, variable: constant(1) },
            TypeCall::SetVariableName { index: 0, name: "One".into() },
            TypeCall::SetVariableDocString { index: 0, text: "One".into() },
            TypeCall::AddVariable { index: 1, variable: constant(-2) },
            TypeCall::SetVariableName { index: 1, name: "Neg".into() },
            TypeCall::SetVariableDocString { index: 1, text: "Neg".into() },
            TypeCall::LayOut,
        ]
    );
    let field = |ty| Variable::Field { ty };
    assert_eq!(
        on_type(&calls, 5),
        vec![
            TypeCall::SetGuid(guid(0x400)),
            TypeCall::SetDocString("Doc".into()),
            TypeCall::SetHelpContext(4),
            TypeCall::SetVersion(1, 0),
            TypeCall::SetAlignment(4),
            TypeCall::AddVariable { index: 0, variable: field(TypeDesc::Simple(3)) },
            TypeCall::SetVariableName { index: 0, name: "f".into() },
            TypeCall::SetVariableDocString { index: 0, text: "f".into() },
            TypeCall::AddVariable { index: 1, variable: field(TypeDesc::Named(TypeRef::Local(4))) },
            TypeCall::SetVariableName { index: 1, name: "e".into() },
            TypeCall::SetVariableDocString { index: 1, text: "e".into() },
        ]
    );
    assert_eq!(on_type(&calls, 6)[..2], [TypeCall::SetGuid(guid(0x902)), TypeCall::SetVersion(1, 0)]);
    // Array types keep their shape.
    a.types = vec![record_type(
        "R",
        vec![(
            "a",
            TypeDesc::SafeArray(Box::new(TypeDesc::FixedArray(Box::new(TypeDesc::Simple(2)), vec![(3, 1)]))),
        )],
    )];
    let calls = built(&project(vec![a]));
    assert_eq!(
        on_type(&calls, 2)[5],
        TypeCall::AddVariable {
            index: 0,
            variable: field(TypeDesc::SafeArray(Box::new(TypeDesc::FixedArray(Box::new(TypeDesc::Simple(2)), vec![(3, 1)]))))
        }
    );
}

#[test]
fn two_types_cannot_share_a_name() {
    let mut a = class("A");
    a.types = vec![enum_type("a", &[])];
    assert_eq!(build(&project(vec![a])), Err(BuildError::NameConflict("a".into())));
}
