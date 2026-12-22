//! What each call accepts, and what a layout makes of the types.

#[path = "write_msft_support/mod.rs"]
mod support;

use msft_typelib::TypeLib;
use support::*;
use vb6_typelib::write::*;

fn auto(id: i32) -> Function {
    let mut function = sub(id);
    function.vtable_offset = 0;
    function
}

fn property(id: i32, invoke: InvokeKind, params: Vec<Element<TypeRef>>) -> Function {
    let mut function = auto(id);
    function.invoke = invoke;
    function.params = params;
    function
}

fn interface() -> Vec<LibraryCall> {
    vec![create("_C", Kind::Interface)]
}

/// The calls of one interface with these functions, each with its names.
fn with(functions: Vec<(Function, Vec<&str>)>) -> Vec<LibraryCall> {
    let mut calls = interface();
    for (i, (function, names)) in functions.into_iter().enumerate() {
        calls.extend(add(0, i, function, &names));
    }
    calls
}

/// The member id and the next accessor of each function of the first type.
fn links(calls: Vec<LibraryCall>) -> Vec<(i32, u32)> {
    let data = file(calls);
    let lib = TypeLib::parse(&data).unwrap();
    let ti = lib.typeinfo(0).unwrap();
    let funcs: Vec<_> = lib.funcs(&ti).collect();
    funcs
        .iter()
        .enumerate()
        .map(|(i, f)| (lib.func_memid(&ti, i).unwrap(), f.fkccic() >> 16))
        .collect()
}

fn value() -> Element<TypeRef> {
    element(simple(3), 1)
}

fn result() -> Element<TypeRef> {
    element(pointer(simple(3)), 0xa)
}

#[test]
fn accessors_of_a_property_share_an_id_and_form_a_ring() {
    let calls = with(vec![
        (
            property(-1, InvokeKind::PropertyGet, vec![result()]),
            vec!["P", "r"],
        ),
        (auto(-1), vec!["M"]),
        (
            property(-1, InvokeKind::PropertyLet, vec![value()]),
            vec!["P"],
        ),
        (
            property(-1, InvokeKind::PropertySet, vec![value()]),
            vec!["P"],
        ),
    ]);
    // Each is put right after the first, so the last one added comes first.
    assert_eq!(
        links(calls),
        [
            (0x6000_0000, 3),
            (0x6000_0001, 1),
            (0x6000_0000, 0),
            (0x6000_0000, 2)
        ]
    );
}

#[test]
fn an_accessor_without_an_id_takes_the_others() {
    let calls = with(vec![
        (
            property(-1, InvokeKind::PropertyGet, vec![result()]),
            vec!["P", "r"],
        ),
        (
            property(7, InvokeKind::PropertyLet, vec![value()]),
            vec!["P"],
        ),
    ]);
    assert_eq!(links(calls), [(7, 1), (7, 0)]);
}

#[test]
fn an_id_given_to_a_later_accessor_is_replaced_along_with_the_ring() {
    // The second accessor is still without an id when the third brings one.
    let calls = with(vec![
        (
            property(-1, InvokeKind::PropertyGet, vec![result()]),
            vec!["P", "r"],
        ),
        (
            property(-1, InvokeKind::PropertyLet, vec![value()]),
            vec!["P"],
        ),
        (
            property(5, InvokeKind::PropertySet, vec![value()]),
            vec!["P"],
        ),
    ]);
    assert_eq!(
        links(calls),
        [(0x6000_0001, 2), (0x6000_0001, 0), (0x6000_0001, 1)]
    );
}

#[test]
fn members_that_cannot_share_a_name() {
    let get = || property(-1, InvokeKind::PropertyGet, vec![result()]);
    let put = |params| property(-1, InvokeKind::PropertyLet, params);
    let ambiguous = [
        with(vec![(auto(-1), vec!["P"]), (auto(-1), vec!["p"])]),
        with(vec![(auto(-1), vec!["P"]), (put(vec![value()]), vec!["P"])]),
        with(vec![(get(), vec!["P", "r"]), (get(), vec!["P", "r"])]),
        with(vec![
            (
                property(1, InvokeKind::PropertyGet, vec![result()]),
                vec!["P", "r"],
            ),
            (
                property(2, InvokeKind::PropertyLet, vec![value()]),
                vec!["P"],
            ),
        ]),
    ];
    for calls in ambiguous {
        assert_eq!(fails(calls), MsftError::AmbiguousName(0));
    }
    let mut twice = vec![create("E", Kind::Enum)];
    twice.extend(constant(0, 0, "a", 1));
    twice.extend(constant(0, 1, "A", 2));
    assert_eq!(fails(twice), MsftError::AmbiguousName(0));
}

#[test]
fn accessors_that_do_not_agree() {
    let pair = |get: Vec<Element<TypeRef>>,
                names: Vec<&'static str>,
                put: Vec<Element<TypeRef>>,
                rest: Vec<&'static str>| {
        with(vec![
            (property(-1, InvokeKind::PropertyGet, get), names),
            (property(-1, InvokeKind::PropertyLet, put), rest),
        ])
    };
    let index = || element(simple(3), 1);
    let cases = [
        // The setter takes one value more than the getter's arguments.
        pair(
            vec![index(), result()],
            vec!["P", "i", "r"],
            vec![value()],
            vec!["P"],
        ),
        // Names and types of the shared arguments are the same.
        pair(
            vec![index(), result()],
            vec!["P", "i", "r"],
            vec![index(), value()],
            vec!["P", "j"],
        ),
        pair(
            vec![index(), result()],
            vec!["P", "i", "r"],
            vec![element(simple(8), 1), value()],
            vec!["P", "i"],
        ),
        // So is the mark of a locale argument.
        pair(
            vec![index(), result()],
            vec!["P", "i", "r"],
            vec![element(simple(3), 5), value()],
            vec!["P", "i"],
        ),
        // A setter needs something to set; it is not named, as no list of names fits it.
        {
            let mut calls = pair(vec![result()], vec!["P", "r"], vec![], vec!["P"]);
            calls.retain(|call| {
                !matches!(
                    call,
                    LibraryCall::Type {
                        call: TypeCall::SetFunctionNames { index: 1, .. },
                        ..
                    }
                )
            });
            for call in &mut calls {
                if let LibraryCall::Type {
                    call: TypeCall::AddFunction { function, .. },
                    ..
                } = call
                {
                    function.id = 5;
                }
            }
            calls
        },
    ];
    for calls in cases {
        assert_eq!(fails(calls), MsftError::InconsistentAccessors(0));
    }
    let agreeing = pair(
        vec![index(), result()],
        vec!["P", "i", "r"],
        vec![index(), value()],
        vec!["P", "i"],
    );
    assert_eq!(links(agreeing), [(0x6000_0000, 1), (0x6000_0000, 0)]);
}

#[test]
fn an_id_of_the_base_cannot_be_given_again() {
    for id in [0x6000_0002, 0x6001_0003] {
        let mut calls = interface();
        calls.push(on(
            0,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ));
        calls.extend(add(0, 0, auto(id), &["F"]));
        assert_eq!(fails(calls), MsftError::DuplicateMember(0));
    }
}

#[test]
fn offsets_the_caller_chose() {
    let at = |offsets: &[u16]| {
        let names = ["A", "B", "C"];
        with(
            offsets
                .iter()
                .zip(names)
                .map(|(&offset, name)| {
                    let mut function = sub(-1);
                    function.vtable_offset = offset;
                    (function, vec![name])
                })
                .collect(),
        )
    };
    let table = |calls| {
        let data = file(calls);
        let lib = TypeLib::parse(&data).unwrap();
        let ti = lib.typeinfo(0).unwrap();
        (
            ti.cb_size_vft(),
            lib.funcs(&ti)
                .map(|f| f.vtable_offset())
                .collect::<Vec<_>>(),
        )
    };
    assert_eq!(table(at(&[0, 8])), (12, vec![0, 9]));
    assert_eq!(table(at(&[8, 12])), (16, vec![9, 13]));
    assert_eq!(table(at(&[12, 8])), (16, vec![13, 9]));
    // A chosen offset with a function placed after the first slot.
    for offsets in [&[8, 0][..], &[0, 0, 12]] {
        assert_eq!(fails(at(offsets)), MsftError::OverlappingSlot(0));
    }
    // Under `IDispatch`, offset 28 is the next slot, and taking it closes it.
    let mut derived = at(&[28, 28]);
    derived.insert(
        1,
        on(
            0,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ),
    );
    assert_eq!(fails(derived), MsftError::OverlappingSlot(0));
    assert_eq!(
        fails(at(&[2])),
        MsftError::InvalidArgument("function table offset")
    );
}

#[test]
fn flags_a_kind_of_type_may_have() {
    for (kind, flags) in [
        (Kind::Enum, 0x40),
        (Kind::Record, 1),
        (Kind::CoClass, 0x40),
        (Kind::Interface, 1),
    ] {
        let calls = vec![create("T", kind), on(0, TypeCall::SetTypeFlags(flags))];
        assert_eq!(fails(calls), MsftError::WrongKind(0));
    }
    // An application object is also predeclared.
    let lines = types(vec![
        create("C", Kind::CoClass),
        on(0, TypeCall::SetTypeFlags(1)),
    ]);
    assert_eq!(
        lines,
        ["type 0 CoClass C guid=- ver=0.0 flags=9 doc=- ctx=0 size=4 vft=0 align=4"]
    );
}

#[test]
fn alignments() {
    for alignment in [0, 3, 32] {
        let calls = vec![
            create("R", Kind::Record),
            on(0, TypeCall::SetAlignment(alignment)),
        ];
        assert_eq!(fails(calls), MsftError::InvalidArgument("alignment"));
    }
    // The word holds the packing asked for and the smaller of it and what the type needs.
    for (kind, alignment, word) in [
        (Kind::Enum, 1, 0x0860),
        (Kind::Enum, 8, 0x2220),
        (Kind::Interface, 2, 0x10a3),
        (Kind::CoClass, 16, 0x2425),
        (Kind::Record, 8, 0x0a21),
    ] {
        let data = file(vec![
            create("T", kind),
            on(0, TypeCall::SetAlignment(alignment)),
        ]);
        let lib = TypeLib::parse(&data).unwrap();
        assert_eq!(lib.typeinfo(0).unwrap().typekind_raw(), word);
    }
}

#[test]
fn functions_a_type_does_not_take() {
    let dispatch = {
        let mut function = sub(1);
        function.kind = FunctionKind::Dispatch;
        function
    };
    for (kind, function) in [
        (Kind::Interface, dispatch),
        (Kind::DispatchInterface, sub(1)),
        (Kind::Enum, sub(1)),
    ] {
        let calls = vec![
            create("T", kind),
            on(0, TypeCall::AddFunction { index: 0, function }),
        ];
        assert_eq!(fails(calls), MsftError::WrongKind(0));
    }
    let adds = |function| {
        vec![
            create("_C", Kind::Interface),
            on(0, TypeCall::AddFunction { index: 0, function }),
        ]
    };
    assert_eq!(
        fails(adds(auto(-2))),
        MsftError::InvalidArgument("member id")
    );
    let mut convention = auto(1);
    convention.calling_convention = 9;
    assert_eq!(
        fails(adds(convention)),
        MsftError::InvalidArgument("invocation kind or calling convention")
    );
    let mut put = property(1, InvokeKind::PropertyLet, vec![value()]);
    put.result = element(simple(3), 0);
    assert_eq!(fails(adds(put)), MsftError::InconsistentAccessors(0));
}

#[test]
fn implemented_types_a_type_does_not_take() {
    let adds = |kind, other| {
        vec![
            create("T", kind),
            create("O", other),
            on(
                0,
                TypeCall::AddImplementedType {
                    index: 0,
                    ty: TypeRef::Local(1),
                },
            ),
        ]
    };
    for (kind, other) in [
        (Kind::Interface, Kind::DispatchInterface),
        (Kind::CoClass, Kind::Enum),
    ] {
        assert_eq!(fails(adds(kind, other)), MsftError::BadImplementedType(0));
    }
    assert_eq!(
        fails(adds(Kind::Record, Kind::Interface)),
        MsftError::WrongKind(0)
    );
    assert_eq!(
        fails(adds(Kind::DispatchInterface, Kind::Interface)),
        MsftError::WrongKind(0)
    );
}

#[test]
fn defaults_are_converted_to_the_type_of_the_parameter() {
    let with_default = |ty: LibraryType, value: Value| {
        let mut function = auto(1);
        function.params = vec![Element {
            ty,
            flags: 0x31,
            default: Some(value),
        }];
        with(vec![(function, vec!["F", "a"])])
    };
    let listed = |ty, value| {
        types(with_default(ty, value))[1]
            .split(['(', ')'])
            .nth(1)
            .unwrap()
            .to_string()
    };
    let cases = [
        (simple(2), Value::Integer(3, 7), "a:2/31=2:7"),
        (simple(3), Value::Double(2.5), "a:3/31=3:2"),
        (simple(3), Value::Double(3.5), "a:3/31=3:4"),
        (simple(11), Value::Integer(3, 2), "a:11/31=11:True"),
        (simple(5), Value::Integer(3, 2), "a:5/31=5:2"),
        (pointer(simple(3)), Value::Integer(2, 1), "a:*3/31=3:1"),
        (simple(12), Value::Integer(2, 1), "a:12/31=2:1"),
    ];
    for (ty, value, text) in cases {
        assert_eq!(listed(ty, value), text);
    }
    let refused = [
        (simple(2), Value::Integer(3, 40000), MsftError::Overflow(0)),
        (simple(9), Value::Integer(3, 1), MsftError::TypeMismatch(0)),
        (simple(30), Value::Integer(3, 0), MsftError::TypeMismatch(0)),
        (
            TypeDesc::FixedArray(Box::new(simple(3)), vec![(2, 0)]),
            Value::Integer(3, 0),
            MsftError::TypeMismatch(0),
        ),
    ];
    for (ty, value, error) in refused {
        assert_eq!(fails(with_default(ty, value)), error);
    }
}

#[test]
fn arrays_that_hold_nothing() {
    let mut calls = vec![create("R", Kind::Record)];
    calls.extend(field(
        0,
        0,
        "f",
        TypeDesc::FixedArray(Box::new(simple(3)), vec![(0, 0)]),
    ));
    assert_eq!(fails(calls), MsftError::SizeTooBig);
}

#[test]
fn an_enumeration_is_described_as_a_long() {
    let mut function = auto(1);
    function.params = vec![Element {
        ty: local(0),
        flags: 0x31,
        default: Some(Value::Integer(2, 1)),
    }];
    let mut calls = vec![create("E", Kind::Enum), create("_C", Kind::Interface)];
    calls.extend(add(1, 0, function, &["F", "a"]));
    assert_eq!(
        types(calls)[2],
        "  func 0x1 F kind=1 invoke=1 cc=4 flags=0 slot=0 (a:<E>/31=3:1) opt=0 -> 25 doc=- ctx=0"
    );
}

/// The field offsets and the size and alignment of the record that is the first type.
fn record_layout(calls: Vec<LibraryCall>) -> (Vec<i32>, i32, u32) {
    let data = file(calls);
    let lib = TypeLib::parse(&data).unwrap();
    let ti = lib.typeinfo(0).unwrap();
    (
        lib.vars(&ti).map(|v| v.offs_value()).collect(),
        ti.size(),
        (ti.typekind_raw() >> 11) & 0x1f,
    )
}

fn record_of(fields: &[LibraryType]) -> Vec<LibraryCall> {
    let mut calls = vec![create("R", Kind::Record)];
    for (index, ty) in fields.iter().enumerate() {
        calls.extend(field(0, index, &format!("f{index}"), ty.clone()));
    }
    calls
}

#[test]
fn a_named_type_is_aligned_no_more_than_its_packing() {
    let mut calls = record_of(&[simple(17), local(1), local(2)]);
    calls.insert(1, create("E", Kind::Enum));
    calls.insert(2, create("A", Kind::Alias));
    calls.insert(3, on(1, TypeCall::SetAlignment(1)));
    calls.insert(4, on(2, TypeCall::SetAlignment(2)));
    calls.insert(5, on(2, TypeCall::SetAlias(simple(3))));
    // The enumeration needs no alignment, the alias two bytes.
    assert_eq!(record_layout(calls), (vec![0, 1, 6], 10, 2));
}

#[test]
fn a_field_without_a_value_moves_the_next_to_the_start() {
    let fields = [simple(3), simple(24), simple(3)];
    assert_eq!(record_layout(record_of(&fields)), (vec![0, 0, 0], 4, 4));
}

#[test]
fn an_empty_field_takes_the_size_below_nothing() {
    let fields = [simple(3), simple(0), simple(17)];
    assert_eq!(record_layout(record_of(&fields)), (vec![0, 4, 3], 4, 4));
}

#[test]
fn the_products_of_array_bounds_wrap() {
    let bytes = |bounds: &[u32]| {
        let bounds = bounds.iter().map(|&n| (n, 0)).collect();
        record_of(&[TypeDesc::FixedArray(Box::new(simple(17)), bounds)])
    };
    // 0x1_0001_0000 elements wrap to 0x10000, which is not below what was multiplied; the
    // size of the record is kept in sixteen bits.
    assert_eq!(record_layout(bytes(&[0x1_0000, 0x1_0001])), (vec![0], 0, 1));
    assert_eq!(fails(bytes(&[0x1_0000, 0x1_0000])), MsftError::SizeTooBig);
    let longs = record_of(&[TypeDesc::FixedArray(
        Box::new(simple(3)),
        vec![(0x4000_0001, 0)],
    )]);
    assert_eq!(fails(longs), MsftError::SizeTooBig);
}

#[test]
fn a_function_takes_one_name_for_itself_and_one_for_each_parameter() {
    let named = |invoke, params: usize, names: &[&str]| {
        let mut function = property(1, invoke, vec![element(simple(3), 1); params]);
        function.vtable_offset = u16::MAX;
        let mut calls = vec![create("_C", Kind::Interface)];
        calls.extend(add(0, 0, function, names));
        calls
    };
    use InvokeKind::{Method, PropertyLet, PropertySet};
    for (invoke, params, names) in [
        (Method, 1, vec!["F"]),
        (Method, 1, vec!["F", "a", "b"]),
        (PropertyLet, 1, vec!["P", "v"]),
        (PropertySet, 0, vec!["P"]),
    ] {
        assert_eq!(
            fails(named(invoke, params, &names)),
            MsftError::ElementNotFound(0),
            "{invoke:?} {names:?}"
        );
    }
    // The value a property is set to has no name.
    for invoke in [PropertyLet, PropertySet] {
        let data = file(named(invoke, 2, &["P", "i"]));
        let lib = TypeLib::parse(&data).unwrap();
        assert_eq!(lib.member_names(0), ["P"]);
    }
}

#[test]
fn empty_names_are_none() {
    let mut calls = vec![create("_C", Kind::Interface), create("E", Kind::Enum)];
    for (index, names) in [["F", ""], ["", "a"], ["", ""]].iter().enumerate() {
        let mut function = property(
            index as i32 + 1,
            InvokeKind::Method,
            vec![element(simple(3), 1)],
        );
        function.vtable_offset = u16::MAX;
        calls.extend(add(0, index, function, names));
    }
    calls.extend(constant(1, 0, "", 1));
    calls.extend(constant(1, 1, "", 2));
    assert_eq!(
        listing(&file(calls))[1..],
        [
            "type 0 Interface _C guid=- ver=0.0 flags=0 doc=- ctx=0 size=4 vft=12 align=4",
            "  func 0x1 F kind=1 invoke=1 cc=4 flags=0 slot=0 (-:3/1) opt=0 -> 25 doc=- ctx=0",
            "  func 0x2 - kind=1 invoke=1 cc=4 flags=0 slot=4 (a:3/1) opt=0 -> 25 doc=- ctx=0",
            "  func 0x3 - kind=1 invoke=1 cc=4 flags=0 slot=8 (-:3/1) opt=0 -> 25 doc=- ctx=0",
            "type 1 Enum E guid=- ver=0.0 flags=0 doc=- ctx=0 size=4 vft=0 align=4",
            "  var 0x40000000 - 22 kind=2 flags=0 3:1 doc=-",
            "  var 0x40000001 - 22 kind=2 flags=0 3:2 doc=-",
        ]
    );
}
