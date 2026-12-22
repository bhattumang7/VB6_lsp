//! Written libraries read back.

#[path = "write_msft_support/mod.rs"]
mod support;

use msft_typelib::TypeLib;
use support::*;
use vb6_typelib::name_hash_ansi;
use vb6_typelib::write::*;

/// How the reader prints the GUID made from the number `n`.
fn id(n: u32) -> String {
    format!("{{{n:08X}-0000-0000-0000-000000000000}}")
}

const DISPATCH: &str = "<stdole2.tlb 2.0 {00020430-0000-0000-C000-000000000046} {00020400-0000-0000-C000-000000000046} 03010000>";

#[test]
fn an_empty_library() {
    let data = file(vec![]);
    assert_eq!(
        listing(&data),
        ["library - guid=- ver=0.0 lcid=0x409/0x0 sys=0x41 flags=0 doc=- ctx=0 file=-"]
    );
    // Header, directory and the two hash tables.
    assert_eq!(data.len(), 0x54 + 15 * 16 + 0x80 + 0x200);
    let lib = TypeLib::parse(&data).unwrap();
    assert_eq!(
        (
            lib.typeinfo_count(),
            lib.dispatchpos(),
            lib.nimpinfos(),
            lib.nametablecount()
        ),
        (0, -1, 0, 0)
    );
    assert_eq!(lib.guid_hash_data().unwrap(), [0xff; 0x80]);
    assert_eq!(lib.name_hash_data().unwrap(), [0xff; 0x200]);
    for segment in [0, 1, 2, 3, 5, 7, 8, 9, 10, 11, 12, 13, 14] {
        assert_eq!(lib.segment(segment), None);
    }
}

#[test]
fn library_attributes() {
    let data = file(vec![
        LibraryCall::SetCustomData(guid(0x77 << 96), 9782),
        LibraryCall::SetLocale(0),
        LibraryCall::SetName("Lib".into()),
        LibraryCall::SetDocString("About".into()),
        LibraryCall::SetHelpContext(7),
        LibraryCall::SetHelpFile("a.hlp".into()),
        LibraryCall::SetVersion(2, 1),
        LibraryCall::SetGuid(guid(0x11 << 96)),
        LibraryCall::SetLibraryFlags(6),
    ]);
    assert_eq!(
        listing(&data),
        [format!(
            "library Lib guid={} ver=2.1 lcid=0x409/0x0 sys=0x51 flags=6 doc=\"About\" ctx=7 file=\"a.hlp\" [{}=3:9782]",
            id(0x11),
            id(0x77)
        )]
    );
}

#[test]
fn a_locale_that_is_set_is_recorded_twice() {
    let data = file(vec![LibraryCall::SetLocale(0x407)]);
    let lib = TypeLib::parse(&data).unwrap();
    assert_eq!((lib.lcid(), lib.lcid2()), (0x407, 0x407));
}

#[test]
#[should_panic(expected = "comparison rules of locale 0x40e")]
fn a_locale_that_compares_names_its_own_way_is_refused() {
    let _ = file(vec![LibraryCall::SetLocale(0x40e)]);
}

#[test]
fn names_are_hashed_under_the_library_locale() {
    // Irish English folds the hyphen-like and accented letters by a table of its own.
    for (locale, hashed_under) in [(0, 0x409), (0x407, 0x409), (0x1809, 0x1809)] {
        let data = file(vec![
            LibraryCall::SetLocale(locale),
            LibraryCall::SetName("Caf\u{c6}".into()),
        ]);
        let hash = (name_hash_ansi(b"Caf\xc6", hashed_under) as u16).to_le_bytes();
        // The only entry: no owner, end of its chain, 4 bytes long, unflagged.
        let mut entry = [0xff; 8].to_vec();
        entry.extend([4, 0]);
        entry.extend(hash);
        entry.extend(b"Caf\xc6");
        let (start, length) = TypeLib::parse(&data).unwrap().segment(7).unwrap();
        assert_eq!(data[start..start + length], entry, "{locale:#x}");
    }
    assert_ne!(
        name_hash_ansi(b"Caf\xc6", 0x409) as u16,
        name_hash_ansi(b"Caf\xc6", 0x1809) as u16
    );
}

#[test]
#[should_panic(expected = "hash the names already stored again under locale 0x1809")]
fn a_locale_that_hashes_differently_after_a_name_is_not_ported() {
    let _ = file(vec![
        LibraryCall::SetName("A".into()),
        LibraryCall::SetLocale(0x1809),
    ]);
}

#[test]
fn name_characters_are_counted_in_bytes_of_the_code_page() {
    let calls = [LibraryCall::SetName("\u{4e00}b".into()), LibraryCall::Save];
    let data = write_msft(&calls, encoding_rs::GBK).unwrap();
    let lib = TypeLib::parse(&data).unwrap();
    assert_eq!((lib.nametablecount(), lib.nametablechars()), (1, 3));
}

#[test]
fn a_dual_interface_its_class_and_events() {
    let mut get = sub(0x40030000);
    get.invoke = InvokeKind::PropertyGet;
    get.params = vec![element(pointer(simple(8)), 0xa)];
    let mut put = sub(0x40030000);
    put.invoke = InvokeKind::PropertyLet;
    put.vtable_offset = 32;
    put.params = vec![element(simple(8), 1)];
    let mut run = sub(0x60030000);
    run.vtable_offset = 36;
    run.flags = 0x40;
    run.optional_params = 1;
    run.params = vec![
        element(pointer(simple(3)), 1),
        Element {
            ty: pointer(simple(12)),
            flags: 0x31,
            default: Some(Value::Integer(2, -1)),
        },
    ];
    let mut event = sub(1);
    event.kind = FunctionKind::Dispatch;
    event.vtable_offset = 0;
    event.result = element(simple(24), 0);
    event.params = vec![element(simple(3), 1)];

    let mut calls = vec![
        create("_Thing", Kind::Interface),
        create("Thing", Kind::CoClass),
        create("__Thing", Kind::DispatchInterface),
        on(1, TypeCall::SetGuid(guid(0x100 << 96))),
        on(1, TypeCall::SetVersion(1, 2)),
        on(1, TypeCall::SetTypeFlags(2)),
        on(1, TypeCall::SetCustomData(guid(0x78 << 96), 0)),
        on(1, TypeCall::SetDocString("A thing".into())),
        on(1, TypeCall::SetHelpContext(5)),
        on(0, TypeCall::SetCustomData(guid(0x77 << 96), 3)),
        on(0, TypeCall::SetTypeFlags(0x1d0)),
        on(0, TypeCall::SetGuid(guid(0x200 << 96))),
        on(0, TypeCall::SetVersion(1, 2)),
        on(
            0,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ),
        on(2, TypeCall::SetTypeFlags(0x90)),
        on(2, TypeCall::SetGuid(guid(0x300 << 96))),
        on(
            2,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ),
    ];
    calls.extend(add(0, 0, get, &["Caption", "Caption"]));
    calls.extend(add(0, 1, put, &["Caption"]));
    calls.extend(add(0, 2, run, &["Run", "count", "extra"]));
    calls.push(on(
        0,
        TypeCall::SetFunctionDocString {
            index: 2,
            text: "Runs".into(),
        },
    ));
    calls.push(on(
        0,
        TypeCall::SetFunctionHelpContext {
            index: 2,
            context: 9,
        },
    ));
    calls.push(on(0, TypeCall::LayOut));
    calls.push(on(
        1,
        TypeCall::AddImplementedType {
            index: 0,
            ty: TypeRef::Local(0),
        },
    ));
    calls.push(on(
        1,
        TypeCall::SetImplementedTypeFlags { index: 0, flags: 1 },
    ));
    calls.extend(add(2, 0, event, &["Changed", "value"]));
    calls.push(on(2, TypeCall::LayOut));
    calls.push(on(
        1,
        TypeCall::AddImplementedType {
            index: 1,
            ty: TypeRef::Local(2),
        },
    ));
    calls.push(on(
        1,
        TypeCall::SetImplementedTypeFlags { index: 1, flags: 3 },
    ));
    calls.push(on(1, TypeCall::LayOut));

    let data = file(calls);
    assert_eq!(
        listing(&data)[1..],
        [
            format!("type 0 Dispatch _Thing guid={} ver=1.2 flags=11d0 doc=- ctx=0 size=4 vft=40 align=4 [{}=3:3]", id(0x200), id(0x77)),
            format!("  base {DISPATCH} inherits 7+2"),
            "  func 0x40030000 Caption kind=1 invoke=2 cc=4 flags=0 slot=28 (Caption:*8/a) opt=0 -> 25 doc=- ctx=0".into(),
            "  func 0x40030000 Caption kind=1 invoke=4 cc=4 flags=0 slot=32 (-:8/1) opt=0 -> 25 doc=- ctx=0".into(),
            "  func 0x60030000 Run kind=1 invoke=1 cc=4 flags=40 slot=36 (count:*3/1, extra:*12/31=2:-1) opt=1 -> 25 doc=\"Runs\" ctx=9".into(),
            format!("type 1 CoClass Thing guid={} ver=1.2 flags=2 doc=\"A thing\" ctx=5 size=4 vft=0 align=4 [{}=3:0]", id(0x100), id(0x78)),
            "  implements <_Thing> 1".into(),
            "  implements <__Thing> 3".into(),
            format!("type 2 Dispatch __Thing guid={} ver=0.0 flags=1090 doc=- ctx=0 size=4 vft=4 align=4", id(0x300)),
            "  dispatch base".into(),
            "  func 0x1 Changed kind=4 invoke=1 cc=4 flags=0 slot=0 (value:3/1) opt=0 -> 24 doc=- ctx=0".into(),
        ]
    );
    let lib = TypeLib::parse(&data).unwrap();
    assert_eq!(
        (lib.dispatchpos(), lib.nimpinfos(), lib.imp_files().count()),
        (1, 1, 1)
    );
    // An offset the caller chose is stored with its lowest bit set; a dispatch function has none.
    let stored = |t| {
        let ti = lib.typeinfo(t).unwrap();
        lib.funcs(&ti)
            .map(|f| f.vtable_offset())
            .collect::<Vec<_>>()
    };
    assert_eq!((stored(0), stored(2)), (vec![29, 33, 37], vec![0]));
    // What a reader must allocate: the description, its parameters, pointers and default.
    let ti = lib.typeinfo(0).unwrap();
    let sizes: Vec<_> = lib.funcs(&ti).map(|f| f.funcdesc_size()).collect();
    assert_eq!(sizes, [52 + 16 + 8, 52 + 16, 52 + 2 * 16 + 8 + 8 + 24]);
}

#[test]
fn enum_members() {
    let mut calls = vec![
        create("Colour", Kind::Enum),
        on(0, TypeCall::SetGuid(guid(0x400 << 96))),
        on(0, TypeCall::SetDocString("Colour".into())),
        on(0, TypeCall::SetVersion(1, 0)),
    ];
    let values = [
        ("Zero", 0),
        ("Top", 0x3ff_ffff),
        ("Beyond", 0x400_0000),
        ("Negative", -1),
        ("Lowest", i32::MIN),
    ];
    for (i, (name, value)) in values.iter().enumerate() {
        calls.extend(constant(0, i, name, *value));
        calls.push(on(
            0,
            TypeCall::SetVariableDocString {
                index: i,
                text: (*name).into(),
            },
        ));
    }
    calls.push(on(0, TypeCall::LayOut));
    let data = file(calls);
    assert_eq!(
        listing(&data)[1..],
        [
            format!("type 0 Enum Colour guid={} ver=1.0 flags=0 doc=\"Colour\" ctx=0 size=4 vft=0 align=4", id(0x400)),
            "  var 0x40000000 Zero 22 kind=2 flags=0 3:0 doc=\"Zero\"".into(),
            "  var 0x40000001 Top 22 kind=2 flags=0 3:67108863 doc=\"Top\"".into(),
            "  var 0x40000002 Beyond 22 kind=2 flags=0 3:67108864 doc=\"Beyond\"".into(),
            "  var 0x40000003 Negative 22 kind=2 flags=0 3:-1 doc=\"Negative\"".into(),
            "  var 0x40000004 Lowest 22 kind=2 flags=0 3:-2147483648 doc=\"Lowest\"".into(),
        ]
    );
    let lib = TypeLib::parse(&data).unwrap();
    let ti = lib.typeinfo(0).unwrap();
    // The two small values are held in the record itself.
    let inline: Vec<_> = lib.vars(&ti).map(|v| v.offs_value() < 0).collect();
    assert_eq!(inline, [true, true, false, false, false]);
    assert_eq!(lib.segment(11).unwrap().1, 3 * 8);
}

#[test]
fn record_fields_take_offsets_by_their_alignment() {
    let mut calls = vec![
        create("Inner", Kind::Record),
        create("Outer", Kind::Record),
        create("Choice", Kind::Enum),
        create("_C", Kind::Interface),
        on(0, TypeCall::SetAlignment(4)),
        on(1, TypeCall::SetAlignment(4)),
    ];
    calls.extend(field(0, 0, "a", simple(17)));
    calls.extend(field(0, 1, "b", simple(2)));
    calls.extend(field(0, 2, "c", simple(17)));
    let fields = [
        ("flag", simple(11)),
        ("nested", local(0)),
        ("byte", simple(17)),
        ("number", simple(5)),
        ("choice", local(2)),
        ("object", pointer(local(3))),
        ("list", array(simple(8))),
        (
            "fixed",
            TypeDesc::FixedArray(Box::new(simple(2)), vec![(3, 0), (2, -1)]),
        ),
        ("any", simple(12)),
        ("last", simple(17)),
    ];
    for (i, (name, ty)) in fields.into_iter().enumerate() {
        calls.extend(field(1, i, name, ty));
    }
    let data = file(calls);
    assert_eq!(
        listing(&data)[1..],
        [
            "type 0 Record Inner guid=- ver=0.0 flags=0 doc=- ctx=0 size=6 vft=0 align=2",
            "  var 0x40000000 a 17 kind=0 flags=0 at 0 doc=-",
            "  var 0x40000001 b 2 kind=0 flags=0 at 2 doc=-",
            "  var 0x40000002 c 17 kind=0 flags=0 at 4 doc=-",
            "type 1 Record Outer guid=- ver=0.0 flags=0 doc=- ctx=0 size=64 vft=0 align=4",
            "  var 0x40000000 flag 11 kind=0 flags=0 at 0 doc=-",
            "  var 0x40000001 nested <Inner> kind=0 flags=0 at 2 doc=-",
            "  var 0x40000002 byte 17 kind=0 flags=0 at 8 doc=-",
            "  var 0x40000003 number 5 kind=0 flags=0 at 12 doc=-",
            "  var 0x40000004 Choice <Choice> kind=0 flags=0 at 20 doc=-",
            "  var 0x40000005 object *<_C> kind=0 flags=0 at 24 doc=-",
            "  var 0x40000006 list []8 kind=0 flags=0 at 28 doc=-",
            "  var 0x40000007 fixed 2[3@0,2@-1] kind=0 flags=0 at 32 doc=-",
            "  var 0x40000008 any 12 kind=0 flags=0 at 44 doc=-",
            "  var 0x40000009 last 17 kind=0 flags=0 at 60 doc=-",
            "type 2 Enum Choice guid=- ver=0.0 flags=0 doc=- ctx=0 size=4 vft=0 align=4",
            "type 3 Interface _C guid=- ver=0.0 flags=0 doc=- ctx=0 size=4 vft=0 align=4",
        ]
    );
    let lib = TypeLib::parse(&data).unwrap();
    let ti = lib.typeinfo(1).unwrap();
    let sizes: Vec<_> = lib.vars(&ti).map(|v| v.vardesc_size()).collect();
    assert_eq!(sizes, [36, 36, 36, 36, 36, 44, 44, 36 + 8 + 4 + 16, 36, 36]);
}

#[test]
fn an_alias_keeps_an_earlier_interface_id() {
    let data = file(vec![
        create("_C", Kind::Interface),
        create("_C___v0", Kind::Alias),
        on(1, TypeCall::SetGuid(guid(7 << 96))),
        on(1, TypeCall::SetVersion(1, 0)),
        on(1, TypeCall::SetTypeFlags(0x10)),
        on(1, TypeCall::SetAlias(local(0))),
    ]);
    assert_eq!(
        listing(&data)[2..],
        [
            format!(
                "type 1 Alias _C___v0 guid={} ver=1.0 flags=10 doc=- ctx=0 size=4 vft=0 align=4",
                id(7)
            ),
            "  alias <_C>".into(),
        ]
    );
}

fn imported(n: u128, kind: ImportedKind) -> ImportedType {
    ImportedType {
        library: guid(0x500 << 96),
        major: 3,
        minor: 1,
        lcid: 9,
        file: "c:\\libs\\other.tlb".into(),
        type_guid: guid(n << 96),
        kind,
        shape: Default::default(),
    }
}

#[test]
fn types_of_other_libraries_share_one_file_entry() {
    let kinds = [
        ImportedKind::Enum,
        ImportedKind::Record,
        ImportedKind::Interface,
        ImportedKind::DispatchInterface,
        ImportedKind::Class,
        ImportedKind::Alias { of_variant: true },
    ];
    let mut function = sub(1);
    function.params = kinds
        .iter()
        .enumerate()
        .map(|(i, k)| {
            element(
                TypeDesc::Named(TypeRef::Imported(imported(0x600 + i as u128, *k))),
                1,
            )
        })
        .collect();
    // The same type again takes the same record.
    function.params.push(element(
        pointer(TypeDesc::Named(TypeRef::Imported(imported(
            0x600,
            ImportedKind::Enum,
        )))),
        1,
    ));
    let mut calls = vec![create("_C", Kind::Interface)];
    calls.extend(add(
        0,
        0,
        function,
        &["F", "a", "b", "c", "d", "e", "f", "g"],
    ));
    let data = file(calls);
    let other = |n: u32, flags: u32| format!("<other.tlb 3.1 {} {} {flags:08x}>", id(0x500), id(n));
    assert_eq!(
        listing(&data)[2],
        format!(
            "  func 0x1 F kind=1 invoke=1 cc=4 flags=0 slot=28 (a:{}/1, b:{}/1, c:{}/1, d:{}/1, e:{}/1, F:{}/1, g:*{}/1) opt=0 -> 25 doc=- ctx=0",
            other(0x600, 0x0001_0000),
            other(0x601, 0x0101_0001),
            other(0x602, 0x0301_0002),
            other(0x603, 0x0401_0003),
            other(0x604, 0x0501_0004),
            other(0x605, 0x0601_0005),
            other(0x600, 0x0001_0000),
        )
    );
    let lib = TypeLib::parse(&data).unwrap();
    assert_eq!((lib.nimpinfos(), lib.dispatchpos()), (6, -1));
    let files: Vec<_> = lib
        .imp_files()
        .map(|f| (f.filename(), f.lcid(), f.size_field(), f.entry_size()))
        .collect();
    assert_eq!(files, [(Some("other.tlb"), 9, 9 * 4 + 1, 24)]);
    // The library's GUID entry is marked 2, each type's with the reference to its record.
    let owners: Vec<_> = lib.guids().map(|g| g.hreftype()).collect();
    assert_eq!(owners, [2, 1, 13, 25, 37, 49, 61]);
}

#[test]
fn optional_default_values_of_every_kind_and_a_param_array() {
    let defaults = [
        (3, Value::Integer(3, 5)),
        (3, Value::Integer(3, -5)),
        (2, Value::Integer(2, 300)),
        (11, Value::Integer(11, -1)),
        (17, Value::Integer(17, 200)),
        (6, Value::Integer(6, 12345)),
        (9, Value::Integer(9, 0)),
        (10, Value::Integer(3, -2147352572)),
        (4, Value::Single(1.5)),
        (5, Value::Double(2.25)),
        (8, Value::String("hi".into())),
        (8, Value::String(String::new())),
    ];
    let mut function = sub(1);
    function.optional_params = defaults.len() as i16;
    function.params = std::iter::once(element(simple(3), 1))
        .chain(defaults.iter().map(|(vt, v)| Element {
            ty: simple(*vt),
            flags: 0x31,
            default: Some(v.clone()),
        }))
        .collect();
    let mut array_of_variants = sub(2);
    array_of_variants.vtable_offset = 32;
    array_of_variants.optional_params = -1;
    array_of_variants.params = vec![element(pointer(array(simple(12))), 1)];
    let mut calls = vec![create("_C", Kind::Interface)];
    let names = [
        "F", "p0", "p1", "p2", "p3", "p4", "p5", "p6", "p7", "p8", "p9", "p10", "p11", "p12",
    ];
    calls.extend(add(0, 0, function, &names[..defaults.len() + 2]));
    calls.extend(add(0, 1, array_of_variants, &["G", "rest"]));
    assert_eq!(
        types(calls)[1..],
        [
            "  func 0x1 F kind=1 invoke=1 cc=4 flags=0 slot=28 (p0:3/1, p1:3/31=3:5, p2:3/31=3:-5, p3:2/31=2:300, \
             p4:11/31=11:True, p5:17/31=17:200, p6:6/31=6:1.2345, p7:9/31=3:0, \
             p8:10/31=10:ERROR(0x80020004), p9:4/31=4:1.5, p10:5/31=5:2.25, p11:8/31=8:\"hi\", p12:8/31=8:\"\") opt=12 -> 25 doc=- ctx=0",
            "  func 0x2 G kind=1 invoke=1 cc=4 flags=0 slot=32 (rest:*[]12/1) opt=-1 -> 25 doc=- ctx=0",
        ]
    );
}

/// A `Sub` that takes the next place in the function table.
fn auto(id: i32) -> Function {
    let mut function = sub(id);
    function.vtable_offset = 0;
    function
}

#[test]
fn functions_are_inserted_at_their_index() {
    let mut calls = vec![create("_C", Kind::Interface)];
    calls.extend(add(0, 0, auto(1), &["A"]));
    calls.extend(add(0, 1, auto(2), &["B"]));
    calls.extend(add(0, 0, auto(3), &["C"]));
    calls.extend(add(0, 2, auto(4), &["D"]));
    let data = file(calls);
    let lib = TypeLib::parse(&data).unwrap();
    let ti = lib.typeinfo(0).unwrap();
    let members: Vec<_> = (0..4)
        .map(|i| {
            (
                lib.func_name(&ti, i).unwrap(),
                lib.func_memid(&ti, i).unwrap(),
            )
        })
        .collect();
    assert_eq!(members, [("C", 3), ("A", 1), ("D", 4), ("B", 2)]);
    let positions: Vec<_> = lib.funcs(&ti).map(|f| f.info() >> 16).collect();
    assert_eq!(positions, [0, 1, 2, 3]);
}

#[test]
fn names_that_differ_only_in_case_share_the_first_spelling() {
    let mut calls = vec![
        LibraryCall::SetName("Value".into()),
        create("E", Kind::Enum),
        create("_C", Kind::Interface),
    ];
    calls.extend(constant(0, 0, "value", 1));
    calls.extend(add(1, 0, sub(1), &["VALUE"]));
    let data = file(calls);
    assert_eq!(
        listing(&data),
        [
            "library Value guid=- ver=0.0 lcid=0x409/0x0 sys=0x41 flags=0 doc=- ctx=0 file=-",
            "type 0 Enum E guid=- ver=0.0 flags=0 doc=- ctx=0 size=4 vft=0 align=4",
            "  var 0x40000000 Value 22 kind=2 flags=0 3:1 doc=-",
            "type 1 Interface _C guid=- ver=0.0 flags=0 doc=- ctx=0 size=4 vft=32 align=4",
            "  func 0x1 Value kind=1 invoke=1 cc=4 flags=0 slot=28 () opt=0 -> 25 doc=- ctx=0",
        ]
    );
    let lib = TypeLib::parse(&data).unwrap();
    let names: Vec<_> = lib
        .names()
        .map(|n| (n.name(), n.hreftype(), n.name_flags()))
        .collect();
    // The first type with a member of the name owns it: the enum, for its constant.
    assert_eq!(
        names,
        [("Value", 0, 0x20), ("E", 0, 0x38), ("_C", 0x64, 0x38)]
    );
    assert_eq!((lib.nametablecount(), lib.nametablechars()), (3, 8));
}

#[test]
fn names_in_one_hash_bucket_are_chained_newest_first() {
    // Case and W or V, Y or U are folded, so "Aw" and "Av" hash alike without being one name.
    let data = file(vec![
        create("Aw", Kind::Enum),
        create("Av", Kind::Enum),
        create("Ay", Kind::Enum),
        create("Au", Kind::Enum),
    ]);
    let lib = TypeLib::parse(&data).unwrap();
    let names: Vec<_> = lib
        .names()
        .map(|n| (n.name(), n.offset() as i32, n.hashcode(), n.next_hash()))
        .collect();
    let (av, au) = (names[0].2, names[2].2);
    assert_eq!(
        names,
        [
            ("Aw", 0, av, -1),
            ("Av", 16, av, 0),
            ("Ay", 32, au, -1),
            ("Au", 48, au, 32)
        ]
    );
    let buckets = lib.name_hash_data().unwrap();
    let head = |hash: u16| {
        i32::from_le_bytes(
            buckets[usize::from(hash % 128) * 4..][..4]
                .try_into()
                .unwrap(),
        )
    };
    assert_eq!((head(av), head(au)), (16, 48));
}

#[test]
fn guids_in_one_hash_bucket_are_chained() {
    // The same words in another order hash alike: here one word 1, first or last.
    let data = file(vec![
        LibraryCall::SetGuid(guid(1 << 96)),
        LibraryCall::SetCustomData(guid(1 << 8), 1),
    ]);
    let lib = TypeLib::parse(&data).unwrap();
    let entries: Vec<_> = lib.guids().map(|g| (g.hreftype(), g.next_hash())).collect();
    assert_eq!(entries, [(-2, -1), (-1, 0)]);
    let buckets = lib.guid_hash_data().unwrap();
    assert_eq!(buckets[4..8], 24i32.to_le_bytes());
    assert_eq!(buckets[0..4], [0xff; 4]);
}

#[test]
fn more_than_255_members() {
    let mut calls = vec![create("E", Kind::Enum), create("_C", Kind::Interface)];
    for i in 0..300usize {
        calls.extend(constant(0, i, &format!("c{i}"), i as i32));
        let mut function = sub(i as i32);
        function.vtable_offset = 28 + 4 * i as u16;
        calls.extend(add(1, i, function, &[&format!("f{i}")]));
    }
    let lines = types(calls);
    assert_eq!(lines.len(), 602);
    assert_eq!(
        lines[0],
        "type 0 Enum E guid=- ver=0.0 flags=0 doc=- ctx=0 size=4 vft=0 align=4"
    );
    assert_eq!(
        lines[301],
        "type 1 Interface _C guid=- ver=0.0 flags=0 doc=- ctx=0 size=4 vft=1228 align=4"
    );
    for i in 0..300 {
        assert_eq!(
            lines[1 + i],
            format!(
                "  var {:#x} c{i} 22 kind=2 flags=0 3:{i} doc=-",
                0x4000_0000 + i
            )
        );
        assert_eq!(
            lines[302 + i],
            format!("  func {i:#x} f{i} kind=1 invoke=1 cc=4 flags=0 slot={} () opt=0 -> 25 doc=- ctx=0", 28 + 4 * i)
        );
    }
}

#[test]
fn long_strings() {
    let text = "x".repeat(0x7fff);
    let name = "n".repeat(255);
    let data = file(vec![
        create(&name, Kind::Enum),
        on(0, TypeCall::SetDocString(text.clone())),
    ]);
    let lib = TypeLib::parse(&data).unwrap();
    let ti = lib.typeinfo(0).unwrap();
    assert_eq!(lib.name(ti.name_offset()), Some(name.as_str()));
    assert_eq!(lib.string(ti.docstring_offset()), Some(text.as_str()));
    // The length has sixteen bits.
    let longest = "y".repeat(0xffff);
    let data = file(vec![LibraryCall::SetDocString(longest)]);
    assert!(data
        .windows(6)
        .any(|w| w == [0xff, 0xff, b'y', b'y', b'y', b'y']));
    let too_long = "x".repeat(0x1_0000);
    assert_eq!(
        fails(vec![
            create("E", Kind::Enum),
            on(0, TypeCall::SetDocString(too_long.clone()))
        ]),
        MsftError::TooLong(too_long)
    );
    // A name's length has ten bits; the flags of a type name take the bits above them.
    let data = file(vec![create(&"n".repeat(0x3ff), Kind::Enum)]);
    let at = data.windows(8).position(|w| w == b"nnnnnnnn").unwrap();
    assert_eq!(data[at - 4..at - 2], [0xff, 0x3b]);
    let too_long = "n".repeat(0x400);
    assert_eq!(
        fails(vec![create(&too_long, Kind::Enum)]),
        MsftError::TooLong(too_long)
    );
}

#[test]
fn text_is_stored_in_the_code_page() {
    let data = file(vec![LibraryCall::SetName("Caf\u{e9}".into())]);
    let lib = TypeLib::parse(&data).unwrap();
    assert_eq!(lib.name_bytes(lib.name_offset()), Some(&b"Caf\xe9"[..]));
    assert_eq!(
        fails(vec![LibraryCall::SetName("\u{3b1}".into())]),
        MsftError::Unmappable("\u{3b1}".into())
    );
}

#[test]
fn equal_dispatch_ids_are_written_as_given_and_missing_ones_assigned() {
    let mut calls = vec![
        create("_C", Kind::Interface),
        on(
            0,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ),
    ];
    // Then two members without an id, the second of which would be given the id the last
    // already has.
    for (i, (id, name)) in [(5, "A"), (-1, "C"), (-1, "D"), (0x6002_0002, "E")]
        .into_iter()
        .enumerate()
    {
        calls.extend(add(0, i, auto(id), &[name]));
    }
    let data = file(calls.clone());
    let lib = TypeLib::parse(&data).unwrap();
    let ti = lib.typeinfo(0).unwrap();
    let ids: Vec<_> = (0..4).map(|i| lib.func_memid(&ti, i).unwrap()).collect();
    assert_eq!(ids, [5, 0x6002_0001, 0x6002_0004, 0x6002_0002]);
    // Two methods cannot have one id.
    calls.extend(add(0, 4, auto(5), &["F"]));
    assert_eq!(fails(calls), MsftError::DuplicateMember(0));
}

#[test]
fn an_interface_derived_from_one_of_the_library() {
    let mut calls = vec![
        create("_A", Kind::Interface),
        create("_B", Kind::Interface),
        on(
            0,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ),
        on(
            1,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Local(0),
            },
        ),
    ];
    let mut automatic = sub(1);
    automatic.vtable_offset = 0;
    calls.extend(add(0, 0, automatic.clone(), &["A"]));
    automatic.id = 2;
    calls.extend(add(1, 0, automatic, &["B"]));
    assert_eq!(
        types(calls),
        [
            "type 0 Interface _A guid=- ver=0.0 flags=1000 doc=- ctx=0 size=4 vft=32 align=4"
                .to_string(),
            format!("  base {DISPATCH} inherits 7+2"),
            "  func 0x1 A kind=1 invoke=1 cc=4 flags=0 slot=28 () opt=0 -> 25 doc=- ctx=0".into(),
            "type 1 Interface _B guid=- ver=0.0 flags=1000 doc=- ctx=0 size=4 vft=36 align=4"
                .into(),
            "  base <_A> inherits 8+3".into(),
            "  func 0x2 B kind=1 invoke=1 cc=4 flags=0 slot=32 () opt=0 -> 25 doc=- ctx=0".into(),
        ]
    );
}

#[test]
fn calls_that_cannot_be_written() {
    let class = || create("C", Kind::CoClass);
    assert_eq!(write_msft(&[], WINDOWS_1252), Err(MsftError::NotSaved));
    assert_eq!(
        write_msft(&[class()], WINDOWS_1252),
        Err(MsftError::NotSaved)
    );
    assert_eq!(fails(vec![LibraryCall::Save]), MsftError::NotSaved);
    assert_eq!(
        fails(vec![on(0, TypeCall::LayOut)]),
        MsftError::NoSuchType(0)
    );
    assert_eq!(
        fails(vec![
            class(),
            on(
                0,
                TypeCall::AddImplementedType {
                    index: 0,
                    ty: TypeRef::Local(3)
                }
            )
        ]),
        MsftError::NoSuchType(3)
    );
    let missing = |type_index, index| MsftError::NoSuchMember { type_index, index };
    assert_eq!(
        fails(vec![
            class(),
            on(
                0,
                TypeCall::AddImplementedType {
                    index: 1,
                    ty: TypeRef::Dispatch
                }
            )
        ]),
        MsftError::ElementNotFound(0)
    );
    assert_eq!(
        fails(vec![
            class(),
            on(0, TypeCall::SetImplementedTypeFlags { index: 0, flags: 0 })
        ]),
        missing(0, 0)
    );
    assert_eq!(
        fails(vec![
            class(),
            on(
                0,
                TypeCall::AddFunction {
                    index: 1,
                    function: sub(1)
                }
            )
        ]),
        missing(0, 1)
    );
    assert_eq!(
        fails(vec![
            class(),
            on(
                0,
                TypeCall::SetFunctionDocString {
                    index: 0,
                    text: "x".into()
                }
            )
        ]),
        missing(0, 0)
    );
    assert_eq!(
        fails(vec![
            class(),
            on(
                0,
                TypeCall::SetFunctionHelpContext {
                    index: 0,
                    context: 1
                }
            )
        ]),
        missing(0, 0)
    );
    assert_eq!(
        fails(vec![
            class(),
            on(
                0,
                TypeCall::SetFunctionNames {
                    index: 0,
                    names: vec![]
                }
            )
        ]),
        missing(0, 0)
    );
    assert_eq!(
        fails(vec![
            class(),
            on(
                0,
                TypeCall::SetVariableName {
                    index: 0,
                    name: "x".into()
                }
            )
        ]),
        missing(0, 0)
    );
    assert_eq!(
        fails(vec![
            class(),
            on(
                0,
                TypeCall::SetVariableDocString {
                    index: 0,
                    text: "x".into()
                }
            )
        ]),
        missing(0, 0)
    );
    let variable = Variable::Field { ty: simple(3) };
    assert_eq!(
        fails(vec![
            create("R", Kind::Record),
            on(0, TypeCall::AddVariable { index: 1, variable })
        ]),
        missing(0, 1)
    );
    let mut calls = vec![create("_C", Kind::Interface)];
    calls.extend(add(0, 0, sub(1), &["F", "extra"]));
    assert_eq!(fails(calls), MsftError::ElementNotFound(0));
    let two_bases = vec![
        create("_C", Kind::Interface),
        on(
            0,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ),
        on(
            0,
            TypeCall::AddImplementedType {
                index: 1,
                ty: TypeRef::Dispatch,
            },
        ),
    ];
    assert_eq!(fails(two_bases), MsftError::WrongKind(0));
    let mut inside_itself = vec![create("R", Kind::Record)];
    inside_itself.extend(field(0, 0, "r", local(0)));
    assert_eq!(fails(inside_itself), MsftError::Circular(0));
    let own_base = vec![
        create("_C", Kind::Interface),
        on(
            0,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Local(0),
            },
        ),
    ];
    assert_eq!(fails(own_base), MsftError::Circular(0));
    let mut function = sub(1);
    function.params = vec![Element {
        ty: simple(3),
        flags: 0x31,
        default: None,
    }];
    let mut calls = vec![create("_C", Kind::Interface)];
    calls.extend(add(0, 0, function, &["F", "a"]));
    assert_eq!(
        fails(calls),
        MsftError::BadDefault("a member of type 0".into())
    );
}

/// An imported type laid out as given.
fn shaped(n: u128, kind: ImportedKind, size: u32, alignment: u16, flags: u16) -> ImportedType {
    let mut ty = imported(n, kind);
    ty.shape = TypeShape {
        index: 0,
        size,
        alignment,
        flags,
        interface: None,
    };
    ty
}

#[test]
fn imported_types_take_the_room_their_library_gives_them() {
    let named = |ty| TypeDesc::Named(TypeRef::Imported(ty));
    let mut calls = vec![
        create("R", Kind::Record),
        create("A", Kind::Alias),
        on(0, TypeCall::SetAlignment(8)),
    ];
    let fields = [
        simple(17),
        named(shaped(1, ImportedKind::Record, 6, 2, 0)),
        named(shaped(
            2,
            ImportedKind::Alias { of_variant: true },
            16,
            8,
            0,
        )),
        named(shaped(3, ImportedKind::Enum, 4, 4, 0)),
        simple(17),
    ];
    for (index, ty) in fields.into_iter().enumerate() {
        calls.extend(field(0, index, &format!("f{index}"), ty));
    }
    let class = shaped(4, ImportedKind::Class, 4, 4, 0);
    calls.push(on(1, TypeCall::SetAlias(named(class))));
    let data = file(calls);
    let lib = TypeLib::parse(&data).unwrap();
    let record = lib.typeinfo(0).unwrap();
    assert_eq!(
        lib.vars(&record)
            .map(|v| v.offs_value())
            .collect::<Vec<_>>(),
        [0, 2, 8, 24, 28]
    );
    assert_eq!((record.size(), lib.typeinfo(1).unwrap().size()), (32, 4));
}

/// A dual interface of another library with four members of its own below `IDispatch`.
fn base(flags: u16, kind: ImportedKind) -> ImportedType {
    let mut ty = shaped(1, kind, 4, 4, flags);
    ty.shape.interface = Some(InterfaceShape {
        depth: 2,
        inherited: 7,
        functions: 4,
        table_size: 44,
        member_ids: vec![0x6000_0000, 0x6001_0000, 0x6002_0000, 5],
    });
    ty
}

#[test]
fn an_interface_derived_from_another_librarys_counts_on_from_it() {
    // Dispatchable and replaceable pass on; a dual dispatch interface can be derived from.
    for (kind, flags, passed) in [
        (ImportedKind::Interface, 0x0200, 0),
        (ImportedKind::Interface, 0x1800, 0x1800),
        (ImportedKind::DispatchInterface, 0x1040, 0x1000),
    ] {
        let ty = TypeRef::Imported(base(flags, kind));
        let mut calls = vec![
            create("_C", Kind::Interface),
            on(0, TypeCall::AddImplementedType { index: 0, ty }),
        ];
        let mut function = sub(-1);
        function.vtable_offset = u16::MAX;
        calls.extend(add(0, 0, function, &["F"]));
        let data = file(calls);
        let lib = TypeLib::parse(&data).unwrap();
        let ti = lib.typeinfo(0).unwrap();
        assert_eq!(
            (ti.flags(), ti.cb_size_vft(), ti.datatype2()),
            (passed, 48, (11 << 16) | 3)
        );
        assert_eq!(lib.func_memid(&ti, 0), Some(0x6003_0000));
    }
}

#[test]
fn what_cannot_be_derived_from_another_librarys_type() {
    let derive = |ty: ImportedType| {
        vec![
            create("_C", Kind::Interface),
            on(
                0,
                TypeCall::AddImplementedType {
                    index: 0,
                    ty: TypeRef::Imported(ty),
                },
            ),
        ]
    };
    assert_eq!(
        fails(derive(base(0, ImportedKind::DispatchInterface))),
        MsftError::BadImplementedType(0)
    );
    assert_eq!(
        fails(derive(imported(1, ImportedKind::Interface))),
        MsftError::InvalidArgument("a base without its interface")
    );
    let mut calls = derive(base(0, ImportedKind::Interface));
    let mut function = sub(5);
    function.vtable_offset = u16::MAX;
    calls.extend(add(0, 0, function, &["F"]));
    assert_eq!(fails(calls), MsftError::DuplicateMember(0));
}

#[test]
fn custom_data_set_again_is_replaced_and_variables_insert_at_their_index() {
    let mut calls = vec![
        LibraryCall::SetCustomData(guid(0x77 << 96), 1),
        LibraryCall::SetCustomData(guid(0x78 << 96), 2),
        LibraryCall::SetCustomData(guid(0x77 << 96), 3),
        create("E", Kind::Enum),
        on(0, TypeCall::SetCustomData(guid(0x78 << 96), 4)),
        on(0, TypeCall::SetCustomData(guid(0x78 << 96), 5)),
    ];
    calls.extend(constant(0, 0, "b", 2));
    calls.extend(constant(0, 0, "a", 1));
    let lines = listing(&file(calls));
    assert!(
        lines[0].ends_with(&format!("file=- [{}=3:2] [{}=3:3]", id(0x78), id(0x77))),
        "{}",
        lines[0]
    );
    assert_eq!(
        lines[1..],
        [
            format!(
                "type 0 Enum E guid=- ver=0.0 flags=0 doc=- ctx=0 size=4 vft=0 align=4 [{}=3:5]",
                id(0x78)
            ),
            "  var 0x40000000 a 22 kind=2 flags=0 3:1 doc=-".into(),
            "  var 0x40000001 b 22 kind=2 flags=0 3:2 doc=-".into(),
        ]
    );
}

#[test]
#[should_panic(expected = "store a date given as a value of its own")]
fn a_date_given_as_a_whole_number_cannot_be_stored() {
    let mut calls = vec![create("E", Kind::Enum)];
    let variable = Variable::Constant {
        value: Value::Integer(7, 1),
    };
    calls.push(on(0, TypeCall::AddVariable { index: 0, variable }));
    let _ = file(calls);
}
