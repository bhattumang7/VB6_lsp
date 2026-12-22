#[allow(dead_code)]
mod write_support;

use vb6_typelib::write::*;
use write_support::imported_type;

const I2: u16 = 2;
const I4: u16 = 3;
const BSTR: u16 = 8;
const HRESULT: u16 = 25;
const OPT: u16 = 0x11;
const OPT_DEFAULT: u16 = 0x31;

fn simple(vt: u16) -> ProjectType {
    TypeDesc::Simple(vt)
}

fn element(ty: ProjectType, flags: u16) -> Element<NamedType> {
    Element { ty, flags, default: None }
}

fn defaulted(value: Value) -> Element<NamedType> {
    Element { ty: simple(I4), flags: OPT_DEFAULT, default: Some(value) }
}

fn retval(vt: u16) -> Element<NamedType> {
    element(TypeDesc::Pointer(Box::new(simple(vt))), 0xa)
}

fn member(name: &str, id: i32, invoke: InvokeKind, slot: u16, params: Vec<Element<NamedType>>) -> Member {
    Member {
        name: name.into(),
        id,
        kind: FunctionKind::PureVirtual,
        invoke,
        calling_convention: 4,
        params: params.into_iter().map(|e| ("p".to_string(), e)).collect(),
        optional_params: 0,
        vtable_offset: slot,
        result: element(simple(HRESULT), 0),
        flags: 0,
        doc_string: None,
        help_context: 0,
    }
}

fn method(name: &str, params: Vec<Element<NamedType>>) -> Member {
    member(name, 0x6003_0000, InvokeKind::Method, 28, params)
}

fn old(member: Member) -> EarlierMember {
    EarlierMember { member, explicit_id: false }
}

fn procedure(member: &Member) -> CurrentMember<'_> {
    CurrentMember { member, explicit_id: false, source: MemberSource::Procedure }
}

fn variable(member: &Member) -> CurrentMember<'_> {
    CurrentMember { member, explicit_id: false, source: MemberSource::Variable }
}

fn run(
    set: MemberSet,
    earlier: &[EarlierMember],
    current: &[CurrentMember],
) -> Result<MemberMatching, CompatibilityError> {
    match_members("_C", set, earlier, current, encoding_rs::WINDOWS_1252, &|a, b| a == b)
}

fn broken(what: Incompatibility) -> Result<MemberMatching, CompatibilityError> {
    Err(CompatibilityError::Incompatible(what))
}

fn kept(current: usize, id: i32, slot: u16) -> KeptMember {
    KeptMember { current, id, vtable_offset: Some(slot) }
}

#[test]
fn continued_members_keep_identifiers_and_positions() {
    let a = member("A", 0x6003_0000, InvokeKind::Method, 28, vec![]);
    let b = member("B", 0x6003_0001, InvokeKind::Method, 32, vec![]);
    let restricted = Member { flags: 1, ..method("QueryInterface", vec![]) };
    let now_b = method("b", vec![]);
    let now_a = method("A", vec![]);
    let earlier = [old(restricted), old(a), old(b)];
    let same = run(MemberSet::Interface, &earlier, &[procedure(&now_b), procedure(&now_a)]).unwrap();
    assert_eq!(same, MemberMatching { kept: vec![kept(1, 0x6003_0000, 28), kept(0, 0x6003_0001, 32)], grown: false });
    assert_eq!(same.interface_version((1, 4)), (1, 4));

    let added = method("C", vec![]);
    let more = run(MemberSet::Interface, &earlier, &[procedure(&now_b), procedure(&now_a), procedure(&added)]).unwrap();
    assert_eq!(more.kept, same.kept);
    assert!(more.grown);
    assert_eq!(more.interface_version((1, 4)), (1, 5));
}

#[test]
fn a_missing_member_breaks() {
    let get = member("P", 7, InvokeKind::PropertyGet, 28, vec![retval(I4)]);
    let missing = |invoke| broken(Incompatibility::MissingMember { owner: "_C".into(), member: "P".into(), invoke });
    assert_eq!(run(MemberSet::Interface, &[old(get.clone())], &[]), missing(InvokeKind::PropertyGet));
    let put = member("P", 7, InvokeKind::PropertyLet, 32, vec![element(simple(I4), 1)]);
    assert_eq!(run(MemberSet::Interface, &[old(put.clone())], &[]), missing(InvokeKind::PropertyLet));
    // The read accessor is not excused by its identifier being in use.
    let holder = CurrentMember { explicit_id: true, ..procedure(&put) };
    assert_eq!(run(MemberSet::Interface, &[old(get)], &[holder]), missing(InvokeKind::PropertyGet));
}

#[test]
fn a_missing_writer_passes_while_its_identifier_is_in_use() {
    let get = member("P", 7, InvokeKind::PropertyGet, 28, vec![retval(I4)]);
    let put = member("P", 7, InvokeKind::PropertyLet, 32, vec![element(simple(I4), 1)]);
    let result = run(MemberSet::Interface, &[old(get.clone()), old(put)], &[procedure(&get)]).unwrap();
    assert_eq!(result, MemberMatching { kept: vec![kept(0, 7, 28)], grown: true });
}

#[test]
fn a_variable_is_continued_at_its_read_accessor() {
    let get = member("V", 0x4003_0000, InvokeKind::PropertyGet, 28, vec![retval(I4)]);
    let put = member("V", 0x4003_0000, InvokeKind::PropertyLet, 32, vec![element(simple(I4), 1)]);
    let earlier = [old(get.clone()), old(put.clone())];
    let current = [variable(&get), variable(&put)];
    let result = run(MemberSet::Interface, &earlier, &current).unwrap();
    assert_eq!(result, MemberMatching { kept: vec![kept(0, 0x4003_0000, 28)], grown: false });

    let other = member("W", 0, InvokeKind::PropertyGet, 0, vec![retval(I4)]);
    let result = run(MemberSet::Interface, &earlier, &[variable(&get), variable(&put), variable(&other)]).unwrap();
    assert!(result.grown);
}

#[test]
fn explicit_identifiers_must_agree() {
    let was = method("A", vec![]);
    let other = Member { id: 5, ..was.clone() };
    let changed =
        broken(Incompatibility::MemberIdChanged { owner: "_C".into(), member: "A".into(), invoke: InvokeKind::Method });
    let explicit_old = [EarlierMember { member: was.clone(), explicit_id: true }];
    let explicit = |m| CurrentMember { explicit_id: true, ..procedure(m) };
    assert_eq!(run(MemberSet::Interface, &explicit_old, &[procedure(&was)]), changed);
    assert_eq!(run(MemberSet::Interface, &explicit_old, &[explicit(&other)]), changed);
    assert_eq!(run(MemberSet::Interface, &[old(was.clone())], &[explicit(&other)]), changed);
    for earlier in [&explicit_old[..], &[old(was.clone())]] {
        let result = run(MemberSet::Interface, earlier, &[explicit(&was)]).unwrap();
        assert_eq!(result.kept, vec![kept(0, 0x6003_0000, 28)]);
    }
}

fn check(was: Member, now: Member, difference: Option<MemberDifference>) {
    let result = run(MemberSet::Interface, &[old(was)], &[procedure(&now)]);
    match difference {
        None => assert_eq!(result, Ok(MemberMatching { kept: vec![kept(0, 0x6003_0000, 28)], grown: false })),
        Some(difference) => assert_eq!(
            result,
            broken(Incompatibility::MemberChanged {
                owner: "_C".into(),
                member: "A".into(),
                invoke: InvokeKind::Method,
                difference
            })
        ),
    }
}

#[test]
fn declaration_differences() {
    use MemberDifference::*;
    let one = |e| method("A", vec![e]);
    let by_value = element(simple(I4), 1);
    let by_reference = element(TypeDesc::Pointer(Box::new(simple(I4))), 3);
    check(one(by_value.clone()), method("A", vec![]), Some(ParameterCount));
    let array = Member { optional_params: -1, ..one(by_value.clone()) };
    check(one(by_value.clone()), array, Some(ParamArray));
    check(one(retval(I4)), one(retval(I2)), Some(ReturnType));
    check(method("A", vec![]), one(retval(I4)), Some(ReturnType));
    check(one(by_value.clone()), one(by_reference), Some(Passing(0)));
    check(one(by_value.clone()), one(element(simple(I4), OPT)), Some(Optional(0)));
    check(one(element(simple(I4), OPT)), one(defaulted(Value::Integer(I4, 0))), Some(HasDefault(0)));
    check(one(by_value.clone()), one(element(simple(BSTR), 1)), Some(ParameterType(0)));
    check(
        method("A", vec![by_value.clone(), by_value.clone()]),
        method("A", vec![by_value.clone(), element(simple(I2), 1)]),
        Some(ParameterType(1)),
    );
    // A locale parameter is not part of the declaration.
    check(one(by_value.clone()), method("A", vec![by_value.clone(), element(simple(I4), 0x5)]), None);
}

#[test]
fn types_compare_by_structure() {
    let one = |ty| method("A", vec![element(ty, 1)]);
    let array = |vt| TypeDesc::SafeArray(Box::new(simple(vt)));
    let fixed = |n| TypeDesc::FixedArray(Box::new(simple(I4)), vec![(n, 0)]);
    let named = |n: &str| TypeDesc::Named(NamedType::Class(n.into()));
    let differs = Some(MemberDifference::ParameterType(0));
    check(one(array(I4)), one(array(I4)), None);
    check(one(array(I4)), one(array(I2)), differs);
    check(one(fixed(2)), one(fixed(2)), None);
    check(one(fixed(2)), one(fixed(3)), differs);
    check(one(named("X")), one(named("X")), None);
    check(one(named("X")), one(named("Y")), differs);
    check(one(named("X")), one(simple(I4)), differs);
}

#[test]
fn an_enumeration_and_a_long_stand_for_each_other() {
    let one = |ty| method("A", vec![element(ty, 1)]);
    let of = |name| TypeDesc::Named(name);
    let array = |ty| TypeDesc::SafeArray(Box::new(ty));
    let own = || of(NamedType::Enum("E".into()));
    let imported = |kind| of(NamedType::Imported(imported_type(kind)));
    let differs = Some(MemberDifference::ParameterType(0));
    check(one(own()), one(simple(I4)), None);
    check(one(simple(I4)), one(own()), None);
    check(one(array(own())), one(array(simple(I4))), None);
    check(one(imported(ImportedKind::Enum)), one(simple(I4)), None);
    check(one(own()), one(simple(I2)), differs);
    check(one(imported(ImportedKind::Record)), one(simple(I4)), differs);
}

#[test]
fn default_values_compare_as_their_type_is_stored() {
    let one = |v| method("A", vec![defaulted(v)]);
    let differs = Some(MemberDifference::DefaultValue(0));
    for (a, b, expected) in [
        (Value::Integer(I4, 1), Value::Integer(I4, 1), None),
        (Value::Integer(I4, 1), Value::Integer(I4, 2), differs),
        (Value::Integer(I4, 1), Value::Integer(I2, 1), differs),
        (Value::Integer(I2, 1), Value::Integer(I2, 0x1_0001), None),
        (Value::Integer(17, 1), Value::Integer(17, 0x101), None),
        (Value::Integer(6, 1), Value::Integer(6, 0x1_0000_0001), differs),
        (Value::Integer(20, 1), Value::Integer(20, 2), None),
        (Value::Single(0.0), Value::Single(-0.0), differs),
        (Value::Double(1.5), Value::Double(1.5), None),
        (Value::String("a".into()), Value::String("A".into()), differs),
        (Value::String("a".into()), Value::String("a".into()), None),
        (Value::Double(1.0), Value::Single(1.0), differs),
        (Value::Decimal([1; 16]), Value::Decimal([1; 16]), None),
        (Value::Decimal([1; 16]), Value::Decimal([2; 16]), differs),
        (Value::Decimal([0; 16]), Value::Integer(I4, 0), differs),
        (Value::FileTime(7), Value::FileTime(7), None),
        (Value::FileTime(7), Value::FileTime(8), differs),
        (Value::FileTime(0), Value::Date(0.0), differs),
    ] {
        check(one(a), one(b), expected);
    }
}

#[test]
fn events_are_matched_by_name() {
    let event = member("E", 1, InvokeKind::Method, 0, vec![]);
    let result = run(MemberSet::Events, &[old(event.clone())], &[procedure(&event)]).unwrap();
    assert_eq!(
        result,
        MemberMatching { kept: vec![KeptMember { current: 0, id: 1, vtable_offset: None }], grown: false }
    );
    let added = member("F", 2, InvokeKind::Method, 0, vec![]);
    assert!(run(MemberSet::Events, &[old(event.clone())], &[procedure(&event), procedure(&added)]).unwrap().grown);
    assert_eq!(
        run(MemberSet::Events, &[old(event)], &[procedure(&added)]),
        broken(Incompatibility::MissingMember { owner: "_C".into(), member: "E".into(), invoke: InvokeKind::Method })
    );
    let reserved = member("E", 0x1000_0001, InvokeKind::Method, 0, vec![]);
    assert_eq!(
        run(MemberSet::Events, &[old(reserved.clone())], &[procedure(&reserved)]),
        Err(CompatibilityError::MissingInformation)
    );
}
