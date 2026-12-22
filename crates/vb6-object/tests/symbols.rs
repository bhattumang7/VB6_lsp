mod common;

use common::*;
use vb6_object::{ObjectError, SectionId};

#[test]
fn fixups_between_sections() {
    let (mut builder, first) = program(&[0xAA; 16]);
    let second = code(&mut builder, &[0xBB; 8]);
    // The smaller section goes first: `second` at 0, `first` at 8.
    builder.add_fixup(here(first, 0), here(second, 4), 0).unwrap();
    builder.add_fixup(here(first, 4), here(first, 2), 1).unwrap();
    builder.add_fixup(here(second, 0), here(second, 4), 0xFFFF_FFFE).unwrap();
    builder.add_fixup(here(first, 8), here(SectionId::UNINITIALIZED, 12), 3).unwrap();

    let mut code = vec![0xBB; 8];
    code.extend([0xAA; 16]);
    code[..4].fill(0);
    code[8..20].fill(0);
    let mut expected = Expected::new(&code);
    expected.entry = 8;
    // Places: the uninitialized one, then those in sections in the order the sections were added.
    let (bss, in_first, in_second) = (FIRST, FIRST + 1, FIRST + 2);
    expected.places = vec![at(BSS, 12), at(TEXT, 10), at(TEXT, 4)];
    // Sections in layout order, the newest fixup of each first.
    expected.relocations[TEXT] = vec![
        (0, in_second, DIR32),
        (16, bss, REL32),
        (12, in_first, REL32),
        (8, in_second, DIR32),
    ];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn a_fixup_across_the_end_of_the_last_section_is_overwritten_by_what_follows() {
    let (mut builder, section) = program(&[1; 4]);
    builder.add_fixup(here(section, 2), here(section, 0), 0).unwrap();
    let mut expected = Expected::new(&[1, 1, 0, 0]);
    expected.places = vec![at(TEXT, 0)];
    expected.relocations[TEXT] = vec![(2, FIRST, DIR32)];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn uninitialized_storage_is_rounded_up() {
    let (mut builder, _) = program(&[]);
    assert_eq!(builder.reserve_uninitialized(1), 0);
    assert_eq!(builder.reserve_uninitialized(8), 4);
    assert_eq!(builder.reserve_uninitialized(0), 12);
    assert_eq!(builder.reserve_uninitialized(5), 12);
    let mut expected = Expected::new(&[]);
    expected.uninitialized = 20;
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn symbols_are_listed_by_bucket_newest_first() {
    let (mut builder, section) = program(&[0; 4]);
    builder.define_symbol(b"b", None).unwrap();
    builder.define_symbol(b"a", Some(here(section, 1))).unwrap();
    // The byte 0xB6 is 117 more than "A", so they share a bucket.
    builder.define_symbol(b"A", Some(here(SectionId::UNINITIALIZED, 8))).unwrap();
    builder.define_symbol(b"\xB6", None).unwrap();
    builder.define_symbol(b"#1", Some(here(section, 2))).unwrap();
    builder.define_symbol(b"Z", None).unwrap();
    let mut expected = Expected::new(&[0; 4]);
    // "#1" hashes to 1169, bucket 116; "\u{B6}" and "A" to bucket 65; "Z" 90; "a" 97; "b" 98.
    expected.symbols = vec![
        ("\u{B6}", UNDEFINED),
        ("A", at(BSS, 8)),
        ("Z", UNDEFINED),
        ("a", at(TEXT, 1)),
        ("b", UNDEFINED),
        ("#1", at(TEXT, 2)),
    ];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn names_that_differ_only_in_case_and_hash_alike_are_one_symbol() {
    // The first and the last of 33 characters rotate by the same amount.
    let (a, b) = ("A".to_string() + &"a".repeat(32), "a".repeat(32) + "A");
    let (one, other): (&str, &str) = (a.leak(), b.leak());
    let hash = |name: &str| name.bytes().fold(0u32, |h, b| h.rotate_left(5).wrapping_add(u32::from(b)));
    assert_eq!(hash(one), hash(other));
    let (mut builder, section) = program(&[0; 4]);
    builder.define_symbol(one.as_bytes(), None).unwrap();
    builder.define_symbol(other.as_bytes(), Some(here(section, 0))).unwrap();
    let mut expected = Expected::new(&[0; 4]);
    expected.symbols = vec![(one, at(TEXT, 0))];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn symbol_fixups() {
    let (mut builder, section) = program(&[7; 12]);
    builder.add_symbol_fixup(here(section, 0), b"y", 0).unwrap();
    builder.add_symbol_fixup(here(section, 4), b"x", 1).unwrap();
    builder.define_symbol(b"y", Some(here(section, 8))).unwrap();
    let mut expected = Expected::new(&[0, 0, 0, 0, 0, 0, 0, 0, 7, 7, 7, 7]);
    // "x" is bucket 3 and "y" bucket 4.
    expected.symbols = vec![("x", UNDEFINED), ("y", at(TEXT, 8))];
    expected.relocations[TEXT] = vec![(4, FIRST, REL32), (0, FIRST + 1, DIR32)];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn defining_twice() {
    let (mut builder, section) = program(&[0; 4]);
    builder.define_symbol(b"s", None).unwrap();
    builder.define_symbol(b"s", Some(here(section, 0))).unwrap();
    builder.define_symbol(b"s", Some(here(section, 0))).unwrap();
    builder.define_symbol(b"s", None).unwrap();
    for at in [here(section, 1), here(SectionId::UNINITIALIZED, 0)] {
        let error = builder.define_symbol(b"s", Some(at)).unwrap_err();
        assert!(matches!(&error, ObjectError::DuplicateSymbol(name) if name == "s"));
        assert_eq!(error.to_string(), "symbol defined twice: s");
    }
    let mut expected = Expected::new(&[0; 4]);
    expected.symbols = vec![("s", at(TEXT, 0))];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn unique_symbols() {
    let (mut builder, section) = program(&[0; 4]);
    assert_eq!(builder.define_unique_symbol(Some(here(section, 0))).unwrap(), b"___vba@@00000001");
    builder.define_symbol(b"___vba@@00000002", Some(here(section, 1))).unwrap();
    assert!(matches!(builder.define_unique_symbol(Some(here(section, 2))), Err(ObjectError::DuplicateSymbol(_))));
    assert_eq!(builder.define_unique_symbol(None).unwrap(), b"___vba@@00000003");
    let object = write(builder);
    let mut expected = Expected::new(&[0; 4]);
    expected.symbols = vec![
        ("___vba@@00000001", at(TEXT, 0)),
        ("___vba@@00000002", at(TEXT, 1)),
        ("___vba@@00000003", UNDEFINED),
    ];
    assert_eq!(object, expected.bytes());
}

#[test]
fn exports() {
    let (mut builder, section) = program(&[0; 4]);
    builder.export(b"f", here(section, 0)).unwrap();
    builder.export(b"g", here(SectionId::UNINITIALIZED, 0)).unwrap();
    builder.export(b"f", here(section, 0)).unwrap();
    assert!(matches!(builder.export(b"f", here(section, 1)), Err(ObjectError::DuplicateSymbol(_))));
    let long = "e".repeat(255);
    assert!(matches!(builder.export(long.as_bytes(), here(section, 0)), Err(ObjectError::NameTooLong(name)) if name == long));
    let mut expected = Expected::new(&[0; 4]);
    expected.data[DRECTVE] = b" -export:f -export:g -export:f".to_vec();
    expected.symbols = vec![("f", at(TEXT, 0)), ("g", at(BSS, 0))];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn many_relocations_get_an_extended_count() {
    for count in [0xFFFEu32, 0xFFFF, 0x1_0000] {
        let (mut builder, section) = program(&[1; 4]);
        for _ in 0..count {
            builder.add_fixup(here(section, 0), here(section, 0), 0).unwrap();
        }
        let mut expected = Expected::new(&[0; 4]);
        expected.places = vec![at(TEXT, 0)];
        expected.relocations[TEXT] = vec![(0, FIRST, DIR32); count as usize];
        let object = write(builder);
        assert!(object == expected.bytes(), "{count} relocations");
        let relocations = header_word(&object, TEXT, 24) as usize;
        let first = if count < 0xFFFF { [words(&[0, FIRST]), shorts(&[DIR32])] } else { [words(&[count + 1, 0]), shorts(&[0])] };
        assert_eq!(&object[relocations..relocations + 10], first.concat());
        assert_eq!(header_word(&object, TEXT, 32) & 0xFFFF, count.min(0xFFFF));
        assert_eq!(header_word(&object, TEXT, 36), if count < 0xFFFF { 0x6050_0020 } else { 0x6150_0020 });
    }
}

#[test]
fn names_are_bytes_and_end_at_a_nul() {
    let (mut builder, _) = program(&[]);
    builder.define_symbol(b"\x80\0ignored", None).unwrap();
    let object = write(builder);
    assert_eq!(&object[object.len() - 6..], [words(&[6]), vec![0x80, 0]].concat());
}

/// Two names of equal hash that differ in the case of one Cyrillic letter at each end.
fn cyrillic_pair() -> (Vec<u8>, Vec<u8>) {
    let fill = [0xE0; 32];
    ([&[0xC0][..], &fill].concat(), [&fill[..], &[0xC0]].concat())
}

#[test]
fn case_is_ignored_in_the_code_page_of_the_names() {
    let (one, other) = cyrillic_pair();
    let count = |code_page| {
        let (mut builder, section) = program(&[0; 4]);
        builder.set_code_page(code_page);
        builder.define_symbol(&one, Some(here(section, 0))).unwrap();
        builder.define_symbol(&other, Some(here(section, 1))).map_err(|e| e.to_string())
    };
    // 0xC0 and 0xE0 are one letter in two cases in both code pages.
    let expected = format!("symbol defined twice: {}{}", '\u{410}', "\u{430}".repeat(32));
    assert_eq!(count(encoding_rs::WINDOWS_1251), Err(expected));
}

#[test]
#[should_panic(expected = "double-byte")]
fn comparing_double_byte_names_ignoring_case_is_not_supported() {
    let (mut builder, _) = program(&[]);
    builder.set_code_page(encoding_rs::SHIFT_JIS);
    let fill = [&[0x82, 0xA0].repeat(15)[..], b"x"].concat();
    let (one, other) = ([&b"A"[..], &fill, b"a"].concat(), [&b"a"[..], &fill, b"A"].concat());
    builder.define_symbol(&one, None).unwrap();
    builder.define_symbol(&other, None).unwrap();
}
