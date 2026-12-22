mod common;

use common::*;
use vb6_object::{ObjectError, SectionId};

const THUNK: [u8; 6] = [0xFF, 0x25, 0, 0, 0, 0];

#[test]
fn one_import() {
    let (mut builder, section) = program(&[0xC3; 8]);
    builder.add_import_fixup(here(section, 0), None, b"Fn", 0).unwrap();
    // A relative reference goes straight to the thunk.
    builder.add_import_fixup(here(section, 4), Some(b"msvbvm60.dll"), b"Fn", 1).unwrap();

    // The second library spelling hashes differently, so it is a second library: two thunks,
    // then the section. The displacement runs from the end of the operand at offset 20 of .text
    // back to the second thunk at 6.
    let mut code = [THUNK, THUNK].concat();
    code.extend(words(&[0, 6u32.wrapping_sub(20)]));
    let mut expected = Expected::new(&code);
    expected.entry = 12;
    expected.data[IDATA_2] = vec![0; 40];
    // Two tables of one entry and a terminator each.
    expected.data[IDATA_4] = vec![0; 16];
    expected.data[IDATA_5] = vec![0; 16];

    // Library names by bucket: the upper and lower case spellings.
    let hash = |name: &str| name.bytes().fold(0u32, |h, b| h.rotate_left(5).wrapping_add(u32::from(b)));
    let (upper, lower) = (hash("MSVBVM60.DLL") % 117, hash("msvbvm60.dll") % 117);
    assert!(upper != lower);
    let upper_name = if upper < lower { 0 } else { 14 };
    let lower_name = 14 - upper_name;
    let mut table = if upper < lower { b"MSVBVM60.DLL\0\0msvbvm60.dll\0\0" } else { b"msvbvm60.dll\0\0MSVBVM60.DLL\0\0" }.to_vec();
    let libraries = table.len() as u32;
    table.extend(b"\0\0Fn\0\0\0\0Fn\0\0");
    expected.data[IDATA_6] = table;

    // Places: thunks 0 and 6, lookup 0 and 8, address 0 and 8, then the name offsets.
    expected.places = vec![
        at(TEXT, 0),
        at(TEXT, 6),
        at(IDATA_4, 0),
        at(IDATA_4, 8),
        at(IDATA_5, 0),
        at(IDATA_5, 8),
        at(IDATA_6, 0),
        at(IDATA_6, 14),
        at(IDATA_6, libraries),
        at(IDATA_6, libraries + 6),
    ];
    let place = |n: u32| FIRST + n;
    let (thunk_0, lookup_0, lookup_8, address_0, address_8) = (place(0), place(2), place(3), place(4), place(5));
    let name_of = |offset: u32| if offset == 0 { place(6) } else { place(7) };
    let (hint_0, hint_6) = (place(8), place(9));
    // The absolute reference, then each thunk's own, the newest library first.
    expected.relocations[TEXT] = vec![(12, thunk_0, DIR32), (8, address_0, DIR32), (2, address_8, DIR32)];
    expected.relocations[IDATA_2] = vec![
        (0, lookup_0, DIR32NB),
        (12, name_of(lower_name), DIR32NB),
        (16, address_0, DIR32NB),
        (20, lookup_8, DIR32NB),
        (32, name_of(upper_name), DIR32NB),
        (36, address_8, DIR32NB),
    ];
    expected.relocations[IDATA_4] = vec![(0, hint_0, DIR32NB), (8, hint_6, DIR32NB)];
    expected.relocations[IDATA_5] = vec![(0, hint_0, DIR32NB), (8, hint_6, DIR32NB)];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn ordinals_and_names_from_one_library() {
    let (mut builder, section) = program(&[0x90; 4]);
    builder.add_import_fixup(here(section, 0), Some(b"k"), b"#7", 0).unwrap();
    builder.define_import_symbol(b"s", Some(b"k"), b"ab").unwrap();
    builder.define_import_symbol(b"s", Some(b"k"), b"ab").unwrap();

    let mut code = THUNK.to_vec();
    code.extend(THUNK);
    code.extend([0; 4]);
    let mut expected = Expected::new(&code);
    expected.entry = 12;
    expected.data[IDATA_2] = vec![0; 20];
    // "#7" hashes to 1175, bucket 5; "ab" to 3202, bucket 43: the ordinal comes first.
    expected.data[IDATA_4] = words(&[0x8000_0007, 0, 0]);
    expected.data[IDATA_5] = words(&[0x8000_0007, 0, 0]);
    expected.data[IDATA_6] = b"k.DLL\0\0\0ab\0\0".to_vec();
    // "__imp_s" comes before "s" by bucket.
    let hash = |name: &str| name.bytes().fold(0u32, |h, b| h.rotate_left(5).wrapping_add(u32::from(b))) % 117;
    let slot = ("__imp_s", at(IDATA_5, 4));
    let thunk = ("s", at(TEXT, 6));
    expected.symbols = if hash("__imp_s") < hash("s") { vec![slot, thunk] } else { vec![thunk, slot] };
    expected.places = vec![
        at(TEXT, 0),
        at(TEXT, 6),
        at(IDATA_4, 0),
        at(IDATA_5, 0),
        at(IDATA_5, 4),
        at(IDATA_6, 0),
        at(IDATA_6, 6),
    ];
    let place = |n: u32| FIRST + 2 + n;
    expected.relocations[TEXT] = vec![(12, place(0), DIR32), (2, place(3), DIR32), (8, place(4), DIR32)];
    expected.relocations[IDATA_2] = vec![(0, place(2), DIR32NB), (12, place(5), DIR32NB), (16, place(3), DIR32NB)];
    expected.relocations[IDATA_4] = vec![(4, place(6), DIR32NB)];
    expected.relocations[IDATA_5] = vec![(4, place(6), DIR32NB)];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn an_import_symbol_cannot_take_a_defined_name() {
    let (mut builder, section) = program(&[0; 4]);
    builder.define_symbol(b"s", Some(here(section, 0))).unwrap();
    assert!(matches!(builder.define_import_symbol(b"s", None, b"f"), Err(ObjectError::DuplicateSymbol(name)) if name == "s"));
    builder.define_symbol(b"t", Some(here(SectionId::UNINITIALIZED, 0))).unwrap();
    builder.define_import_symbol(b"u", None, b"f").unwrap();
    assert!(matches!(builder.define_import_symbol(b"u", None, b"g"), Err(ObjectError::DuplicateSymbol(_))));
}

#[test]
fn import_names_have_limits() {
    let (mut builder, section) = program(&[0; 4]);
    let at = here(section, 0);
    builder.add_import_fixup(at, Some(&[b'd'; 264]), &[b'f'; 254], 0).unwrap();
    let dll = "d".repeat(265);
    assert!(matches!(builder.add_import_fixup(at, Some(dll.as_bytes()), b"f", 0), Err(ObjectError::NameTooLong(n)) if n == dll));
    let name = "f".repeat(255);
    let error = builder.define_import_symbol(b"s", None, name.as_bytes()).unwrap_err();
    assert_eq!(error.to_string(), format!("name too long: {name}"));
}
