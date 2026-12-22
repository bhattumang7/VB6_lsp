//! Class settings, class order and type rules of a project's type library.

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

fn of_kind(kind: ModuleKind) -> Class {
    let mut c = class("Thing");
    c.kind = kind;
    c
}

/// A library with a second, always published class, and the calls on the first one's types.
fn beside_another(kind: ModuleKind) -> Vec<LibraryCall> {
    built(&project(vec![of_kind(kind), class("Other")]))
}

fn head_and(first: Vec<LibraryCall>) -> Vec<LibraryCall> {
    let mut calls = library_head();
    calls.extend(first);
    calls
}

/// The whole library of one class without members, with its coclass flags, the calls its
/// settings add to the coclass, and the mark on its default interface.
fn expected(flags: u16, transaction: Option<Guid>, mark: i32) -> Vec<LibraryCall> {
    let mut calls = class_head("Thing", 0);
    for call in &mut calls {
        if let LibraryCall::Type { index: 1, call: TypeCall::SetTypeFlags(f) } = call {
            *f = flags;
        }
    }
    if mark != 0 {
        calls.insert(1, LibraryCall::Type { index: 0, call: TypeCall::SetCustomData(tool_data(), mark) });
    }
    if let Some(id) = transaction {
        let at = calls
            .iter()
            .position(|c| matches!(c, LibraryCall::Type { index: 1, call: TypeCall::SetTypeFlags(_) }))
            .unwrap();
        calls.insert(at + 1, LibraryCall::Type { index: 1, call: TypeCall::SetCustomData(id, 0) });
    }
    let mut calls = head_and(calls);
    calls.extend(class_body(0));
    calls.push(LibraryCall::Save);
    calls
}

fn only(kind: ModuleKind) -> Result<Option<Vec<LibraryCall>>, BuildError> {
    build(&project(vec![of_kind(kind)]))
}

#[test]
fn instancing_decides_publication_and_coclass_flags() {
    assert_eq!(only(class_kind(Instancing::Private)), Ok(None));
    for (instancing, flags) in [
        (Instancing::PublicNotCreatable, 0),
        (Instancing::SingleUse, 0x2),
        (Instancing::GlobalSingleUse, 0x3),
        (Instancing::MultiUse, 0x2),
        (Instancing::GlobalMultiUse, 0x3),
    ] {
        assert_eq!(only(class_kind(instancing)), Ok(Some(expected(flags, None, 0))), "{instancing:?}");
    }
}

#[test]
fn controls_pages_documents_and_designers() {
    use ModuleKind::{Designer, PropertyPage, UserControl, UserDocument};
    for (kind, flags) in [
        (UserControl { public: true, licensed: false }, 0x20),
        (UserControl { public: true, licensed: true }, 0x24),
        (PropertyPage { public: true }, 0),
        (UserDocument { public: true }, 0),
        (Designer { public: true, creatable: false }, 0),
        (Designer { public: true, creatable: true }, 0x2),
    ] {
        assert_eq!(only(kind), Ok(Some(expected(flags, None, 0))), "{kind:?}");
    }
    for kind in [
        UserControl { public: false, licensed: true },
        PropertyPage { public: false },
        UserDocument { public: false },
        Designer { public: false, creatable: true },
    ] {
        assert_eq!(only(kind), Ok(None), "{kind:?}");
        let calls = beside_another(kind);
        assert_eq!(calls, built(&project(vec![class("Other")])), "{kind:?}");
    }
}

#[test]
fn data_and_persistence_settings_mark_the_default_interface() {
    let mark = |instancing, persistable, data_binding, data_source| {
        let kind = ModuleKind::Class(ClassSettings { persistable, data_binding, data_source, ..settings(instancing) });
        only(kind).unwrap().unwrap()
    };
    use DataBinding::{Complex, None as Unbound, Simple};
    use Instancing::{MultiUse, PublicNotCreatable};
    assert_eq!(mark(MultiUse, false, Unbound, true), expected(2, None, 1));
    assert_eq!(mark(MultiUse, false, Simple, false), expected(2, None, 2));
    assert_eq!(mark(MultiUse, false, Complex, false), expected(2, None, 2));
    assert_eq!(mark(MultiUse, true, Unbound, false), expected(2, None, 4));
    assert_eq!(mark(MultiUse, true, Complex, true), expected(2, None, 7));
    // A class that cannot be created is never persistable.
    assert_eq!(mark(PublicNotCreatable, true, Simple, true), expected(0, None, 3));
}

#[test]
fn each_transaction_mode_has_its_attribute() {
    for (transaction, mode, first) in [
        (Transaction::NotSupported, 1, 0x17093cc6u128),
        (Transaction::Required, 2, 0x17093cc5),
        (Transaction::Supported, 3, 0x17093cc8),
        (Transaction::RequiresNew, 4, 0x17093cc7),
    ] {
        assert_eq!(transaction as u32, mode);
        let kind = ModuleKind::Class(ClassSettings { transaction: Some(transaction), ..settings(Instancing::MultiUse) });
        let id = Guid::from_u128(first << 96 | 0x9bd2_11cf_aa4f_304b_f89c_0001);
        assert_eq!(only(kind), Ok(Some(expected(2, Some(id), 0))));
    }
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

fn kept(name: &str, position: u32) -> Class {
    let mut c = class(name);
    c.compatibility = Some(Compatibility { position, old_interface_ids: vec![guid(1)] });
    c
}

#[test]
fn a_class_whose_position_is_passed_over_keeps_only_its_events_and_user_types() {
    let mut lost = kept("B", 1);
    lost.events = Some(EventSet { id: guid(0x300), events: vec![member("Done", 1, InvokeKind::Method, vec![])] });
    lost.types = vec![enum_type("E", &[("One", 1)])];
    lost.procedures = vec![Procedure { public: true, member: member("Run", 2, InvokeKind::Method, vec![]) }];
    let calls = built(&project(vec![kept("A", 0), lost.clone()]));
    let kinds = [
        ("_A", Kind::Interface),
        ("A", Kind::CoClass),
        ("_A___v0", Kind::Alias),
        ("__B", Kind::DispatchInterface),
        ("E", Kind::Enum),
    ];
    assert_eq!(created(&calls), kinds.map(|(n, k)| (n.to_string(), k)));
    assert_eq!(
        on_type(&calls, 3),
        vec![
            TypeCall::SetTypeFlags(0x90),
            TypeCall::SetGuid(guid(0x300)),
            TypeCall::SetHelpContext(0),
            TypeCall::SetVersion(1, 0),
            TypeCall::AddImplementedType { index: 0, ty: TypeRef::Dispatch },
        ]
    );
    assert_eq!(on_type(&calls, 4), vec![TypeCall::SetGuid(guid(0x901)), TypeCall::SetVersion(1, 0)]);
    assert_eq!(calls.last(), Some(&LibraryCall::Save));
}

#[test]
#[should_panic(expected = "public class left out of the library")]
fn naming_a_class_that_was_left_out_is_not_published_yet() {
    let mut a = kept("A", 0);
    a.implements = vec![NamedType::Class("B".into())];
    let _ = build(&project(vec![a, kept("B", 1)]));
}

/// The field of a record holding one value of `ty`.
fn field(ty: ProjectType) -> Result<LibraryType, BuildError> {
    let mut c = class("Thing");
    c.types = vec![record_type("R", vec![("f", ty)])];
    let calls = build(&project(vec![c]))?.unwrap();
    let found = on_type(&calls, 2).into_iter().find_map(|call| match call {
        TypeCall::AddVariable { variable: Variable::Field { ty }, .. } => Some(ty),
        _ => None,
    });
    Ok(found.unwrap())
}

fn simple<R>(vt: u16) -> TypeDesc<R> {
    TypeDesc::Simple(vt)
}

fn pointer<R>(ty: TypeDesc<R>) -> TypeDesc<R> {
    TypeDesc::Pointer(Box::new(ty))
}

fn array<R>(ty: TypeDesc<R>) -> TypeDesc<R> {
    TypeDesc::SafeArray(Box::new(ty))
}

#[test]
fn plain_types_are_translated_or_refused() {
    for vt in 0..=40 {
        let expected = match vt {
            22 => Ok(TypeDesc::Simple(3)),
            0..=14 | 17 | 24 | 25 | 30 | 31 => Ok(TypeDesc::Simple(vt)),
            _ => Err(BuildError::UnsupportedType(vt)),
        };
        assert_eq!(field(TypeDesc::Simple(vt)), expected, "{vt}");
    }
    assert_eq!(field(array(TypeDesc::Simple(22))), Ok(array(TypeDesc::Simple(3))));
    assert_eq!(field(pointer(TypeDesc::Simple(21))), Err(BuildError::UnsupportedType(21)));
}

#[test]
fn objects_of_the_environment_are_published_as_object() {
    let host = || TypeDesc::Named(NamedType::HostObject);
    assert_eq!(field(host()), Ok(TypeDesc::Simple(9)));
    assert_eq!(field(pointer(host())), Ok(TypeDesc::Simple(9)));
    assert_eq!(field(pointer(pointer(host()))), Ok(pointer(TypeDesc::Simple(9))));
    assert_eq!(field(array(host())), Ok(array(TypeDesc::Simple(9))));
    assert_eq!(field(array(pointer(host()))), Ok(array(TypeDesc::Simple(9))));
}

#[test]
fn a_coclass_of_another_library_cannot_be_named() {
    let named = |ty: NamedType| field(TypeDesc::Named(ty));
    let coclass = imported_type(ImportedKind::Class);
    let file = coclass.file.clone();
    assert_eq!(named(NamedType::Imported(coclass)), Err(BuildError::CoClassType(file)));
    let alias = imported_type(ImportedKind::Alias { of_variant: false });
    assert_eq!(named(NamedType::ObjectAlias(alias.clone())), Ok(TypeDesc::Named(TypeRef::Imported(alias))));
}

/// The accessors after the getter of a variable of type `ty`, with the type each takes.
fn setters(ty: ProjectType) -> Vec<(InvokeKind, LibraryType)> {
    let mut c = class("Thing");
    c.variables = vec![variable("X", ty)];
    on_type(&built(&project(vec![c])), 0)
        .into_iter()
        .filter_map(|call| match call {
            TypeCall::AddFunction { function, .. } if function.invoke != InvokeKind::PropertyGet => {
                Some((function.invoke, function.params[0].ty.clone()))
            }
            _ => None,
        })
        .collect()
}

#[test]
fn which_variables_can_be_set() {
    use InvokeKind::{PropertyLet as Let, PropertySet as Set};
    let fixed = TypeDesc::FixedArray(Box::new(TypeDesc::Simple(9)), vec![(2, 0)]);
    assert_eq!(setters(fixed.clone()), [(Let, TypeDesc::FixedArray(Box::new(TypeDesc::Simple(9)), vec![(2, 0)]))]);
    // Any pointer can be set.
    assert_eq!(setters(pointer(simple(3))), [(Let, pointer(simple(3))), (Set, pointer(simple(3)))]);
    // An array can be set when its elements are objects, variants, pointers, arrays or named.
    for element in [TypeDesc::Simple(9), TypeDesc::Simple(12), pointer(simple(3)), array(simple(3))] {
        let kinds: Vec<InvokeKind> = setters(array(element)).into_iter().map(|s| s.0).collect();
        assert_eq!(kinds, [Let, Set]);
    }
    assert_eq!(setters(array(simple(3))), [(Let, array(simple(3)))]);
    assert_eq!(setters(array(fixed)).len(), 1);
    let kind = ImportedKind::Record;
    let named = TypeDesc::Named(NamedType::Imported(imported_type(kind)));
    let out = TypeDesc::Named(TypeRef::Imported(imported_type(kind)));
    assert_eq!(setters(array(named)), [(Let, array(out.clone())), (Set, array(out))]);
    // An alias of an object type takes both.
    let kind = ImportedKind::Alias { of_variant: false };
    let alias = TypeDesc::Named(NamedType::ObjectAlias(imported_type(kind)));
    let out = TypeDesc::Named(TypeRef::Imported(imported_type(kind)));
    assert_eq!(setters(alias), [(Let, out.clone()), (Set, out)]);
    // An object of the environment is only set.
    let host = TypeDesc::Named(NamedType::HostObject);
    assert_eq!(setters(host.clone()), [(Set, TypeDesc::Simple(9))]);
    assert_eq!(setters(pointer(host)), [(Set, TypeDesc::Simple(9))]);
}
