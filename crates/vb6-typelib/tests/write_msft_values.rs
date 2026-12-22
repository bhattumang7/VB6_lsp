//! Stored values, custom data, GUID ownership, variables and default conversion.

#[path = "write_msft_support/mod.rs"]
mod support;

use support::*;
use vb6_typelib::write::*;

const VALUES: usize = 11;
const CUSTOM: usize = 12;
const GUIDS: usize = 5;

fn int(data: &[u8], at: usize) -> i32 {
    i32::from_le_bytes(data[at..at + 4].try_into().unwrap())
}

fn types_in(data: &[u8]) -> usize {
    int(data, 0x20) as usize
}

fn segment(data: &[u8], number: usize) -> &[u8] {
    let entry = 0x54 + types_in(data) * 4 + number * 16;
    let (offset, length) = (int(data, entry), int(data, entry + 4));
    if offset < 0 {
        return &[];
    }
    &data[offset as usize..][..length as usize]
}

fn ints(bytes: &[u8]) -> Vec<i32> {
    (0..bytes.len())
        .step_by(4)
        .map(|at| int(bytes, at))
        .collect()
}

/// The description of a type, whose 0x64 bytes open the file's first segment.
fn info(data: &[u8], index: usize) -> &[u8] {
    &segment(data, 0)[index * 0x64..][..0x64]
}

/// Where the member block of a type starts.
fn members(data: &[u8], index: usize) -> usize {
    int(info(data, index), 4) as usize
}

fn constants(values: &[Value]) -> Vec<LibraryCall> {
    let mut calls = vec![create("E", Kind::Enum)];
    for (index, value) in values.iter().enumerate() {
        let variable = Variable::Constant {
            value: value.clone(),
        };
        calls.push(on(0, TypeCall::AddVariable { index, variable }));
    }
    calls
}

#[test]
fn values_are_packed_when_they_fit_and_shared_when_stored() {
    let cases = [
        (Value::Integer(3, 5), 0x8c00_0005),
        (Value::Integer(3, 0x3ff_ffff), 0x8fff_ffff),
        (Value::Integer(3, -1), 0),
        (Value::Integer(3, 0x400_0000), 8),
        (Value::Integer(3, -1), 0),
        (Value::Integer(2, -1), 0x8800_ffff),
        (Value::Integer(11, -1), 0xac00_ffff),
        (Value::Integer(17, 200), 0xc400_00c8),
        (Value::Integer(10, 1), 0xa800_0001),
        (Value::Integer(22, 7), 0xd800_0007),
        (Value::Integer(9, 0), 0xa400_0000),
        (Value::Integer(13, 0), 0xb400_0000),
        (Value::Single(0.0), 0x9000_0000),
        (Value::Single(1.0), 16),
        (Value::Integer(6, 5), 24),
        (Value::Double(1.0), 36),
        (Value::String("a".into()), 48),
        (Value::String("a".into()), 48),
        (Value::Single(1.0), 16),
    ];
    let values: Vec<Value> = cases.iter().map(|c| c.0.clone()).collect();
    let data = file(constants(&values));
    let block = members(&data, 0) + 4;
    let fields: Vec<u32> = (0..cases.len())
        .map(|i| int(&data, block + i * 20 + 16) as u32)
        .collect();
    assert_eq!(fields, cases.iter().map(|c| c.1).collect::<Vec<u32>>());
    let stored: &[&[u8]] = &[
        &[3, 0, 0xff, 0xff, 0xff, 0xff, 0x57, 0x57],
        &[3, 0, 0, 0, 0, 4, 0x57, 0x57],
        &[4, 0, 0, 0, 0x80, 0x3f, 0x57, 0x57],
        &[6, 0, 5, 0, 0, 0, 0, 0, 0, 0, 0x57, 0x57],
        &[5, 0, 0, 0, 0, 0, 0, 0, 0xf0, 0x3f, 0x57, 0x57],
        &[8, 0, 1, 0, 0, 0, b'a', 0x57],
    ];
    assert_eq!(segment(&data, VALUES), stored.concat());
}

#[test]
fn a_date_constant_is_stored_as_its_double() {
    let data = file(constants(&[Value::Date(1.5)]));
    assert_eq!(int(&data, members(&data, 0) + 4 + 16), 0);
    let mut stored = vec![7, 0];
    stored.extend(1.5f64.to_le_bytes());
    stored.extend([0x57, 0x57]);
    assert_eq!(segment(&data, VALUES), stored);
}

#[test]
fn constants_of_types_that_cannot_be_stored() {
    let refused = [
        (Value::Integer(9, 1), MsftError::TypeMismatch(0)),
        (Value::Integer(13, -1), MsftError::TypeMismatch(0)),
        (Value::Integer(0, 0), MsftError::BadType(0)),
        (Value::Empty, MsftError::BadType(0)),
        (Value::Null, MsftError::BadType(1)),
        (Value::Integer(12, 0), MsftError::BadType(12)),
        (Value::Integer(25, 0), MsftError::BadType(25)),
    ];
    for (value, error) in refused {
        assert_eq!(fails(constants(&[value])), error);
    }
}

#[test]
fn each_kind_of_type_takes_only_its_own_variables() {
    let constant = Variable::Constant {
        value: Value::Integer(3, 0),
    };
    let field = Variable::Field { ty: simple(3) };
    let refused = [
        (Kind::Record, &constant),
        (Kind::Enum, &field),
        (Kind::Interface, &constant),
        (Kind::Interface, &field),
        (Kind::DispatchInterface, &constant),
        (Kind::DispatchInterface, &field),
        (Kind::CoClass, &constant),
        (Kind::CoClass, &field),
        (Kind::Alias, &constant),
        (Kind::Alias, &field),
    ];
    for (kind, variable) in refused {
        // The kind is checked before the index.
        let add = TypeCall::AddVariable {
            index: 7,
            variable: variable.clone(),
        };
        assert_eq!(
            fails(vec![create("T", kind), on(0, add)]),
            MsftError::WrongKind(0)
        );
    }
}

#[test]
fn custom_data_is_chained_newest_first_as_it_is_set() {
    let calls = vec![
        LibraryCall::SetCustomData(guid(0x77 << 96), -1),
        create("E", Kind::Enum),
        on(0, TypeCall::SetCustomData(guid(0x78 << 96), 2)),
        LibraryCall::SetCustomData(guid(0x78 << 96), 3),
        LibraryCall::SetCustomData(guid(0x77 << 96), 4),
    ];
    let data = file(calls);
    assert_eq!(
        ints(segment(&data, CUSTOM)),
        [
            0,
            0x8c00_0004_u32 as i32,
            -1,
            24,
            0x8c00_0002_u32 as i32,
            -1,
            24,
            0x8c00_0003_u32 as i32,
            0,
        ]
    );
    // The library's chain starts at its newest entry, and so does the type's.
    assert_eq!(int(&data, 0x40), 24);
    assert_eq!(int(info(&data, 0), 0x48), 12);
    // The replaced value stays stored, and neither GUID belongs to anything.
    assert_eq!(
        segment(&data, VALUES),
        [3, 0, 0xff, 0xff, 0xff, 0xff, 0x57, 0x57]
    );
    let owners: Vec<i32> = segment(&data, GUIDS)
        .chunks(24)
        .map(|g| int(g, 16))
        .collect();
    assert_eq!(owners, [-1, -1]);
}

/// What each GUID entry of the file belongs to, and the GUID field of each type.
fn owners(data: &[u8]) -> (Vec<i32>, Vec<i32>) {
    let entries = segment(data, GUIDS)
        .chunks(24)
        .map(|g| int(g, 16))
        .collect();
    let types = (0..types_in(data))
        .map(|i| int(info(data, i), 0x2c))
        .collect();
    (entries, types)
}

fn set_guid(index: usize, n: u128) -> LibraryCall {
    on(index, TypeCall::SetGuid(guid(n << 96)))
}

#[test]
fn a_guid_belongs_to_one_thing_at_a_time() {
    let two = || vec![create("A", Kind::Interface), create("B", Kind::Interface)];
    let with = |more: Vec<LibraryCall>| {
        let mut calls = two();
        calls.extend(more);
        calls
    };
    // Setting another, or the same one again, frees the earlier entry for anything.
    let calls = with(vec![
        set_guid(0, 1),
        set_guid(0, 1),
        set_guid(0, 2),
        set_guid(1, 1),
    ]);
    assert_eq!(owners(&file(calls)), (vec![0x64, 0], vec![24, 0]));
    let calls = with(vec![
        set_guid(0, 1),
        on(0, TypeCall::SetGuid(Guid([0; 16]))),
    ]);
    assert_eq!(owners(&file(calls)), (vec![-1], vec![-1, -1]));
    // A GUID first used by custom data takes an owner later, and keeps it.
    let custom = LibraryCall::SetCustomData(guid(1 << 96), 0);
    let calls = with(vec![custom.clone(), set_guid(1, 1), custom]);
    assert_eq!(owners(&file(calls)), (vec![0x64], vec![-1, 0]));

    let library = LibraryCall::SetGuid(guid(1 << 96));
    for more in [
        vec![set_guid(0, 1), set_guid(1, 1)],
        vec![library.clone(), set_guid(0, 1)],
        vec![set_guid(0, 1), library.clone()],
        vec![library.clone(), library],
    ] {
        assert_eq!(fails(with(more)), MsftError::DuplicateGuid);
    }
}

#[test]
fn a_type_with_the_guid_of_idispatch_is_the_one_the_header_names() {
    let dispatch = guid(0x00020400_0000_0000_c000_000000000046);
    let data = file(vec![
        create("A", Kind::Interface),
        create("B", Kind::Interface),
        on(1, TypeCall::SetGuid(dispatch)),
    ]);
    assert_eq!(int(&data, 0x4c), 0x64);
}

/// A library with one method whose one parameter of type `ty` defaults to `value`.
fn with_default(ty: LibraryType, value: Value) -> Vec<LibraryCall> {
    let mut function = sub(1);
    function.vtable_offset = 0;
    function.params = vec![Element {
        ty,
        flags: 0x31,
        default: Some(value),
    }];
    let mut calls = vec![create("_C", Kind::Interface)];
    calls.extend(add(0, 0, function, &["F", "a"]));
    calls
}

/// The value field of that default, and what is stored.
fn stored_default(vt: u16, value: Value) -> (u32, Vec<u8>) {
    let data = file(with_default(simple(vt), value));
    let field = int(&data, members(&data, 0) + 4 + 24) as u32;
    (field, segment(&data, VALUES).to_vec())
}

fn packed(vt: u32, bits: u32) -> (u32, Vec<u8>) {
    (0x8000_0000 | vt << 26 | bits, Vec::new())
}

fn kept(vt: u16, payload: &[u8]) -> (u32, Vec<u8>) {
    let mut bytes = vt.to_le_bytes().to_vec();
    bytes.extend(payload);
    while !bytes.len().is_multiple_of(4) {
        bytes.push(0x57);
    }
    (0, bytes)
}

#[test]
fn a_default_is_converted_to_the_type_of_its_parameter() {
    let real = Value::Double;
    let long = |n: i32| Value::Integer(3, n.into());
    let date = Value::Date;
    let cases = [
        // `True` fills a byte.
        (17, Value::Integer(11, -1), packed(17, 255)),
        (17, Value::Integer(11, 0), packed(17, 0)),
        (17, real(-0.5), packed(17, 0)),
        (17, real(255.25), packed(17, 255)),
        (2, real(-32768.5), packed(2, 0x8000)),
        (2, Value::Single(2.5), packed(2, 2)),
        (2, Value::Integer(17, 200), packed(2, 200)),
        (3, real(-2147483648.5), kept(3, &i32::MIN.to_le_bytes())),
        (3, Value::Integer(11, -1), kept(3, &(-1i32).to_le_bytes())),
        (11, real(0.5), packed(11, 0xffff)),
        (11, long(0), packed(11, 0)),
        (4, long(3), kept(4, &3.0f32.to_le_bytes())),
        (5, Value::Integer(11, -1), kept(5, &(-1.0f64).to_le_bytes())),
        // The exact product is just over a half; the nearest double to it is not.
        (6, real(0.00005), kept(6, &1i64.to_le_bytes())),
        (6, real(-0.00005), kept(6, &(-1i64).to_le_bytes())),
        (6, real(1.5), kept(6, &15_000i64.to_le_bytes())),
        (6, long(3), kept(6, &30_000i64.to_le_bytes())),
        (6, real(0.0), kept(6, &0i64.to_le_bytes())),
        (7, real(2.5), kept(7, &2.5f64.to_le_bytes())),
        (7, long(2), kept(7, &2.0f64.to_le_bytes())),
        (7, real(2_958_465.5), kept(7, &2_958_465.5f64.to_le_bytes())),
        // A `Date` given as such carries the bits of its `Double`.
        (7, date(36526.5), kept(7, &36526.5f64.to_le_bytes())),
        (12, date(-1.25), kept(7, &(-1.25f64).to_le_bytes())),
        // Nothing for a string or an object is a zero, retagged.
        (8, long(0), kept(8, &(-1i32).to_le_bytes())),
        (8, real(0.4), kept(8, &(-1i32).to_le_bytes())),
        (9, long(0), packed(9, 0)),
        (13, Value::Integer(9, 0), packed(13, 0)),
        (9, Value::Integer(13, 0), packed(9, 0)),
        (10, long(7), packed(10, 7)),
        // A `Variant` keeps what it is given.
        (12, Value::Integer(2, 1), packed(2, 1)),
    ];
    for (vt, value, expected) in cases {
        assert_eq!(
            stored_default(vt, value.clone()),
            expected,
            "{vt} from {value:?}"
        );
    }
}

#[test]
fn defaults_that_do_not_fit_their_parameter() {
    let real = Value::Double;
    let long = |n: i32| Value::Integer(3, n.into());
    let overflow = [
        (17, real(255.5)),
        (17, real(-0.75)),
        (17, Value::Integer(2, -1)),
        (2, real(32767.5)),
        (3, real(2147483647.5)),
        (3, real(f64::NAN)),
        (4, real(1e39)),
        (4, real(f64::NAN)),
        (6, real(1e15)),
        (6, real(1e300)),
        (6, real(f64::INFINITY)),
        (7, real(-657_435.0)),
        (7, real(2_958_466.0)),
        (7, long(3_000_000)),
        (8, real(1e10)),
    ];
    for (vt, value) in overflow {
        assert_eq!(
            fails(with_default(simple(vt), value.clone())),
            MsftError::Overflow(0),
            "{vt} from {value:?}"
        );
    }
    let mismatch = [
        (8, long(1)),
        (9, long(1)),
        (9, Value::Integer(9, 1)),
        (10, Value::Integer(10, 0)),
        (30, Value::String("a".into())),
        (31, Value::String("a".into())),
    ];
    for (vt, value) in mismatch {
        assert_eq!(
            fails(with_default(simple(vt), value.clone())),
            MsftError::TypeMismatch(0),
            "{vt} from {value:?}"
        );
    }
    assert_eq!(
        fails(with_default(simple(25), long(0))),
        MsftError::BadType(25)
    );
    // A `Variant` keeps `Empty` and `Null`, which cannot be stored.
    for (value, vt) in [(Value::Empty, 0), (Value::Null, 1)] {
        assert_eq!(
            fails(with_default(simple(12), value)),
            MsftError::BadType(vt)
        );
    }
}

#[test]
#[should_panic(expected = "convert a default of variant type 6 to type 2")]
fn a_currency_default_of_a_parameter_of_another_type_is_not_converted() {
    let _ = file(with_default(simple(2), Value::Integer(6, 1)));
}

#[test]
#[should_panic(expected = "convert a default of variant type 8 to type 3")]
fn a_string_default_of_a_number_is_not_converted() {
    let _ = file(with_default(simple(3), Value::String("1".into())));
}
