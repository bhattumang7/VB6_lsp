//! The type records of the debug file and what refers to them.

mod common;

use common::*;
use vb6_native::*;

const DEBUG: Flags = Flags {
    debug_info: true,
    optimize: false,
    no_aliasing: false,
    fast_code: false,
    remove_overflow_checks: false,
    remove_float_checks: false,
    multithreaded: false,
    unrounded_float: false,
};

const HEADER: [u8; 10] = [0x0c, 0x01, 0x0a, 0x00, 0x03, 0x04, 0x02, 0x00, 0x00, 0x00];

/// Declares one local of each type in `used` and returns their type numbers
/// and the type records without their lengths.
fn describe(types: Vec<TypeDef>, used: &[usize]) -> (Vec<u32>, Vec<Vec<u8>>) {
    let symbols = used
        .iter()
        .map(|&ty| {
            let mut symbol = variable("v", LONG);
            if let SymbolKind::Variable(v) = &mut symbol.kind {
                v.debug_type = Some(TypeId(ty));
            }
            symbol
        })
        .collect();
    let mut module = module(Vec::new(), symbols);
    module.types = types;
    module.procedures[0].locals = (1..=used.len())
        .map(|symbol| Local {
            symbol: SymbolId(symbol),
            zero_fill: false,
        })
        .collect();
    let files = write_module(&module, DEBUG, b"m.bas");

    // Each declaration ends with its type number.
    let mut rest = &files.symbols.bytes()[12..];
    let numbers = used
        .iter()
        .map(|_| {
            // Skip to the type of a declaration named "v".
            let after = &rest[14..];
            let (number, length) = if after[0] == 0x80 {
                (u32::from_le_bytes(after[1..5].try_into().unwrap()), 5)
            } else {
                (u32::from(after[0]), 1)
            };
            rest = &after[length..];
            number
        })
        .collect();

    let debug = files.debug.bytes();
    assert_eq!(&debug[..10], HEADER);
    let mut debug = &debug[10..];
    let mut records = Vec::new();
    while debug[0] == 0x0b {
        let (length, start) = if debug[1] == 0x80 {
            (usize::from(u16::from_le_bytes([debug[2], debug[3]])), 4)
        } else {
            (usize::from(debug[1]), 2)
        };
        records.push(debug[start..start + length].to_vec());
        debug = &debug[start + length..];
    }
    assert_eq!(debug, [7]);
    (numbers, records)
}

/// A record from its leaf and body, padded as records are.
fn record(leaf: u16, body: &[&[u8]]) -> Vec<u8> {
    let mut bytes = leaf.to_le_bytes().to_vec();
    bytes.extend(body.concat());
    // The length word counts towards the alignment.
    let mut left = (4 - (bytes.len() + 2) % 4) % 4;
    while left > 0 {
        bytes.push(0xf0 + left as u8);
        left -= 1;
    }
    bytes
}

fn d(value: u32) -> [u8; 4] {
    value.to_le_bytes()
}

fn w(value: u16) -> [u8; 2] {
    value.to_le_bytes()
}

fn name(text: &str) -> Vec<u8> {
    let mut bytes = vec![text.len() as u8];
    bytes.extend(text.as_bytes());
    bytes
}

/// A field list entry, padded from the start of its record.
fn padded(mut entry: Vec<u8>) -> Vec<u8> {
    let mut left = (4 - entry.len() % 4) % 4;
    while left > 0 {
        entry.push(0xf0 + left as u8);
        left -= 1;
    }
    entry
}

fn field_member(access: u16, ty: u32, offset: u16, field: &str) -> Vec<u8> {
    padded([&w(0x1405)[..], &w(access), &d(ty), &w(offset), &name(field)].concat())
}

fn enumerator(value: &[u8], text: &str) -> Vec<u8> {
    padded([&w(0x0403)[..], &w(3), value, &name(text)].concat())
}

/// A field list: entries are aligned between each other, the last by the
/// record's end.
fn list(entries: &[Vec<u8>]) -> Vec<u8> {
    let mut bytes = w(0x1203).to_vec();
    for entry in entries {
        bytes.extend(entry);
    }
    bytes
}

#[test]
fn primitive_types_need_no_records() {
    let classes: [(u8, u32); 13] = [
        (2, 3),
        (4, 0x10),
        (5, 0x20),
        (6, 0x11),
        (7, 0x21),
        (8, 0x12),
        (9, 0x22),
        (10, 0x40),
        (11, 0x41),
        (12, 0x41),
        (13, 0x13),
        (16, 0x471),
        (19, 3),
    ];
    let types = classes
        .iter()
        .map(|&(class, _)| TypeDef::Scalar(Class(class)))
        .collect();
    let used: Vec<usize> = (0..classes.len()).collect();
    let (numbers, records) = describe(types, &used);
    assert_eq!(numbers, classes.map(|(_, number)| number));
    assert_eq!(records, Vec::<Vec<u8>>::new());

    let none = [0, 1, 14, 21, 24, 25, 27];
    let types = none.map(|class| TypeDef::Scalar(Class(class))).to_vec();
    let (numbers, records) = describe(types, &[0, 1, 2, 3, 4, 5, 6]);
    assert_eq!(numbers, [0; 7]);
    assert_eq!(records, Vec::<Vec<u8>>::new());
}

#[test]
fn fixed_strings_and_arrays() {
    let types = vec![
        TypeDef::FixedString { length: 10 },
        TypeDef::Scalar(Class::LONG),
        TypeDef::FixedArray {
            element: TypeId(1),
            element_size: 4,
            counts: vec![2, 3],
        },
    ];
    let (numbers, records) = describe(types, &[0, 2, 0, 2]);
    // Later uses give the same numbers.
    assert_eq!(numbers, [0x1000, 0x1002, 0x1000, 0x1002]);
    assert_eq!(
        records,
        [
            record(0x1003, &[&d(0x71), &d(0x12), &w(20), &[0]]),
            record(0x1003, &[&d(0x12), &d(0x12), &w(12), &[0]]),
            record(0x1003, &[&d(0x1001), &d(0x12), &w(24), &[0]]),
        ]
    );
}

#[test]
fn numeric_leaves() {
    let numeric = |length: u32| {
        let (_, records) = describe(vec![TypeDef::FixedString { length }], &[0]);
        records[0][10..].to_vec()
    };
    // Twice the length is written.
    assert_eq!(numeric(0x3fff)[..2], [0xfe, 0x7f]);
    assert_eq!(numeric(0x4000)[..6], [0x03, 0x80, 0x00, 0x80, 0x00, 0x00]);
    assert_eq!(numeric(0x8000_0000 - 1)[..4], [0x01, 0x80, 0xfe, 0xff]);
}

fn descriptor(data: u32, element: u32, rank: u32) -> Vec<Vec<u8>> {
    let mut fields = vec![
        field_member(3, 0x21, 0, "Dimensions"),
        field_member(3, data, 0xc, "Data"),
    ];
    for dimension in 1..=rank {
        let at = 0x10 + 8 * (dimension as u16 - 1);
        fields.push(field_member(3, 0x22, at, &format!("Size{dimension}")));
        fields.push(field_member(3, 0x12, at + 4, &format!("LBound{dimension}")));
    }
    vec![
        record(0x1002, &[&d(element), &d(10)]),
        record(
            0x1005,
            &[
                &d(2 + 2 * rank),
                &d(data + 2),
                &d(0),
                &d(0),
                &w(rank as u16 * 8 + 0x18),
                &name("SAFEARRAY"),
            ],
        ),
        record(0x1203, &[&list(&fields)[2..]]),
    ]
}

#[test]
fn array_descriptors() {
    for (rank, written) in [(1, 1), (2, 2), (0, 3)] {
        let types = vec![
            TypeDef::Scalar(Class::LONG),
            TypeDef::ArrayDescriptor {
                element: TypeId(0),
                rank,
            },
        ];
        let (numbers, records) = describe(types, &[1]);
        assert_eq!(numbers, [0x1001]);
        assert_eq!(records, descriptor(0x1000, 0x12, written));
    }
}

#[test]
fn a_dynamic_array_field_is_a_pointer_to_the_descriptor() {
    let types = vec![
        TypeDef::Scalar(Class::LONG),
        TypeDef::ArrayPointer { element: TypeId(0) },
    ];
    let (numbers, records) = describe(types, &[1]);
    assert_eq!(numbers, [0x1000]);
    let mut expected = vec![record(0x1002, &[&d(0x1002), &d(10)])];
    expected.extend(descriptor(0x1001, 0x12, 3));
    assert_eq!(records, expected);
}

#[test]
fn pointers() {
    let pointer = |target_class, marked, target: TypeDef| {
        let types = vec![
            target,
            TypeDef::Pointer {
                target: TypeId(0),
                target_class,
                marked,
            },
        ];
        describe(types, &[1])
    };
    // A pointer to a small primitive has a number of its own.
    let long = TypeDef::Scalar(Class::LONG);
    assert_eq!(
        pointer(Class::LONG, false, long.clone()),
        (vec![0x412], Vec::new())
    );
    assert_eq!(
        pointer(Class::LONG, true, long.clone()),
        (vec![0x1000], vec![record(0x1002, &[&d(0x12), &d(0x2a)])])
    );
    // Classes 18 to 20 and enumerations always take a record.
    for class in [Class::ARRAY, Class(19), Class::RECORD, Class::ENUM] {
        assert_eq!(
            pointer(class, false, long.clone()),
            (vec![0x1000], vec![record(0x1002, &[&d(0x12), &d(10)])])
        );
    }
    // So does a target without a small number.
    let string = TypeDef::Scalar(Class::STRING);
    assert_eq!(
        pointer(Class::STRING, false, string),
        (vec![0x1000], vec![record(0x1002, &[&d(0x471), &d(10)])])
    );
}

fn member(text: &str, ty: usize, offset: i32, shared: bool) -> Member {
    Member {
        name: text.as_bytes().to_vec(),
        debug_type: TypeId(ty),
        offset,
        shared,
    }
}

#[test]
fn records_with_fields() {
    let types = vec![
        TypeDef::Record {
            name: b"R".to_vec(),
            size: 8,
            members: vec![member("a", 1, 0, false), member("s", 2, 4, true)],
        },
        TypeDef::Scalar(Class::LONG),
        TypeDef::FixedString { length: 2 },
    ];
    let (numbers, records) = describe(types, &[0]);
    assert_eq!(numbers, [0x1000]);
    assert_eq!(
        records,
        [
            record(
                0x1005,
                &[&d(2), &d(0x1002), &d(0), &d(0), &w(8), &name("R")]
            ),
            record(0x1003, &[&d(0x71), &d(0x12), &w(4), &[0]]),
            record(
                0x1203,
                &[&list(&[
                    field_member(3, 0x12, 0, "a"),
                    field_member(1, 0x1001, 4, "s"),
                ])[2..]]
            ),
        ]
    );
}

#[test]
fn long_field_lists_continue_in_further_records() {
    let text = "n".repeat(200);
    let types = vec![
        TypeDef::Record {
            name: b"R".to_vec(),
            size: 40,
            members: (0..5).map(|i| member(&text, 1, i * 4, false)).collect(),
        },
        TypeDef::Scalar(Class::LONG),
    ];
    let (_, records) = describe(types, &[0]);
    let field = |i: u16| field_member(3, 0x12, i * 4, &text);
    // Each entry takes 212 bytes; with 220 required, four fit in 1024.
    assert_eq!(records.len(), 3);
    assert_eq!(records[0][6..10], d(0x1001));
    let mut first = list(&[field(0), field(1), field(2), field(3)]);
    first.extend([&w(0x1404)[..], &w(0), &d(0x1002)].concat());
    assert_eq!(records[1], record(0x1203, &[&first[2..]]));
    assert_eq!(records[2], record(0x1203, &[&list(&[field(4)])[2..]]));
}

#[test]
fn enumerations() {
    let types = vec![TypeDef::Enumeration {
        name: b"E".to_vec(),
        members: vec![
            (b"A".to_vec(), 1),
            (b"B".to_vec(), -1),
            (b"C".to_vec(), 0x8000),
        ],
    }];
    let (numbers, records) = describe(types, &[0]);
    assert_eq!(numbers, [0x1000]);
    assert_eq!(
        records,
        [
            record(0x1007, &[&d(3), &d(0x12), &d(0x1001), &name("E")]),
            record(
                0x1203,
                &[&list(&[
                    enumerator(&w(1), "A"),
                    enumerator(&[0x01, 0x80, 0xff, 0xff], "B"),
                    enumerator(&[0x03, 0x80, 0x00, 0x80, 0x00, 0x00], "C"),
                ])[2..]]
            ),
        ]
    );
}

fn built_in(text: &str, list_number: u32, values: &[(&str, u16)]) -> Vec<Vec<u8>> {
    let entries: Vec<Vec<u8>> = values
        .iter()
        .map(|&(text, value)| {
            if text == "True" {
                enumerator(&[0x01, 0x80, 0xff, 0xff], text)
            } else {
                enumerator(&w(value), text)
            }
        })
        .collect();
    vec![
        record(
            0x1007,
            &[
                &d(values.len() as u32),
                &d(0x11),
                &d(list_number),
                &name(text),
            ],
        ),
        record(0x1203, &[&list(&entries)[2..]]),
    ]
}

#[test]
fn boolean_and_variant_are_described_once() {
    let types = vec![
        TypeDef::Scalar(Class::VARIANT),
        TypeDef::Scalar(Class::BOOLEAN),
        TypeDef::Scalar(Class::VARIANT),
    ];
    let (numbers, records) = describe(types, &[0, 1, 2]);
    assert_eq!(numbers, [0x1004, 0x1000, 0x1004]);

    let mut expected = built_in("Boolean", 0x1001, &[("False", 0), ("True", 0)]);
    let values: [(&str, u16); 27] = [
        ("Empty", 0),
        ("Null", 1),
        ("Integer", 2),
        ("Long", 3),
        ("Single", 4),
        ("Double", 5),
        ("Currency", 6),
        ("Date", 7),
        ("String", 8),
        ("Object", 9),
        ("Error", 10),
        ("Boolean", 11),
        ("UnkObject", 13),
        ("Decimal", 14),
        ("Byte", 17),
        ("Integer Array", 0x2002),
        ("Long Array", 0x2003),
        ("Single Array", 0x2004),
        ("Double Array", 0x2005),
        ("Currency Array", 0x2006),
        ("Date Array", 0x2007),
        ("String Array", 0x2008),
        ("Object Array", 0x2009),
        ("Error Array", 0x200a),
        ("Boolean Array", 0x200b),
        ("Variant Array", 0x200c),
        ("UnkObject Array", 0x200d),
    ];
    expected.extend(built_in("VARENUM", 0x1003, &values));

    expected.push(record(
        0x1005,
        &[&d(7), &d(0x1005), &d(0), &d(0), &w(0x10), &name("Variant")],
    ));
    let mut fields = vec![field_member(3, 0x1002, 0, "VarType")];
    for (text, ty) in [
        ("IntegerValue", 0x11),
        ("LongValue", 0x12),
        ("SingleValue", 0x40),
        ("DoubleValue", 0x41),
        ("BooleanValue", 0x1000),
        ("StringValue", 0x471),
    ] {
        fields.push(field_member(3, ty, 8, text));
    }
    expected.push(record(0x1203, &[&list(&fields)[2..]]));
    assert_eq!(records, expected);
}

#[test]
fn the_modules_own_name_gets_a_record_type() {
    let body = vec![stmt(StmtKind::Call(expr(
        LONG,
        ExprKind::Data {
            name: ExternalId(0),
            thread_relative: false,
        },
    )))];
    let mut module = module(body, Vec::new());
    module.externals.push(ExternalName {
        decorated: b"_m".to_vec(),
        module_type: Some(TypeId(0)),
    });
    module.types.push(TypeDef::Record {
        name: b"M".to_vec(),
        size: 0,
        members: Vec::new(),
    });
    let files = write_module(&module, DEBUG, b"m.bas");
    let globals = files.globals.bytes();
    let declaration = [
        0x01, 0x00, 0x14, 0x00, 0x00, b'm', 0x00, 0x06, 0x00, 0x02, 0x02, 0x01, 0x00, 0x21, 0x80,
        0x00, 0x10, 0x00, 0x00,
    ];
    let end = globals.len() - 4;
    assert_eq!(&globals[end - declaration.len()..end], declaration);
    let debug = files.debug.bytes();
    assert_eq!(debug.iter().filter(|&&b| b == 0x0b).count(), 2);
}

#[test]
fn debug_builds_mark_the_code() {
    let files = write_module(&module(Vec::new(), Vec::new()), DEBUG, b"m.bas");
    let code = [
        &PROLOGUE[..PROLOGUE.len() - 1],
        &[0x4f, 0x11, 0x53],
        &[
            0x29, 0x12, 0x00, 0x54, 0x02, 0x4f, 0x12, 0x47, 0x54, 0x01, 0x54, 0x00,
        ],
    ]
    .concat();
    assert_eq!(files.code.bytes(), code);
}
