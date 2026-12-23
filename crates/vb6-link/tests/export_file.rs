//! The export file of a program that exports symbols.

mod common;

use common::*;
use vb6_link::{export_file, Input};

fn input(directives: &str) -> Input {
    let mut a = Obj::new();
    a.section(".drectve", 0x0A00, directives.as_bytes());
    a.input("a.obj")
}

fn file(directives: &str) -> Vec<u8> {
    export_file(&dll_options(), &[input(directives)])
        .unwrap()
        .unwrap()
}

/// A symbol record with a short name.
fn short(name: &str, value: u32, section: u16, class: u8) -> Vec<u8> {
    let mut record = name.as_bytes().to_vec();
    record.resize(8, 0);
    record.extend(words(&[value]));
    record.extend(shorts(&[section, 0]));
    record.extend([class, 0]);
    record
}

/// A symbol record whose name is in the string table.
fn long(offset: u32, value: u32, section: u16, class: u8) -> Vec<u8> {
    let mut record = words(&[0, offset, value]);
    record.extend(shorts(&[section, 0]));
    record.extend([class, 0]);
    record
}

/// The header of the file and of its only section.
fn headers(size: u32, relocations_at: u32, records: u16, symbols_at: u32, symbols: u32) -> Vec<u8> {
    let mut out = shorts(&[0x14C, 1]);
    out.extend(words(&[TIME, symbols_at, symbols]));
    out.extend(shorts(&[0, 0x100]));
    out.extend(b".edata\0\0");
    out.extend(words(&[0, 0, size, 60, relocations_at, 0]));
    out.extend(shorts(&[records, 0]));
    out.extend(words(&[0x4000_0040]));
    out
}

fn relocations(list: &[(u32, u32)]) -> Vec<u8> {
    list.iter()
        .flat_map(|&(at, symbol)| {
            let mut record = words(&[at, symbol]);
            record.extend(shorts(&[7]));
            record
        })
        .collect()
}

fn directory(count: u32) -> Vec<u8> {
    words(&[0, TIME, 0, 0, 1, count, count, 0, 0, 0])
}

#[test]
fn nothing_exported() {
    assert_eq!(export_file(&dll_options(), &[input("")]), Ok(None));
}

#[test]
fn names_in_and_out_of_the_string_table() {
    // Table order by symbol name: ?q, _DllGetVersion, __u, _b.
    let out = file("-export:_b -export:_DllGetVersion -export:?q -export:__u");

    let mut data = directory(4);
    // Addresses of the functions and the names, then the ordinals in name order:
    // DllGetVersion, _u, b, q.
    data.extend(words(&[0; 8]));
    data.extend(shorts(&[1, 2, 3, 0]));
    data.extend(b"p.dll\0q\0DllGetVersion\0_u\0b\0");
    // The names start at 0x50 (DLL name), 0x56 (q), 0x58, 0x66 (_u) and 0x69 (b).
    assert_eq!(data.len(), 0x6B);

    let mut expected = headers(0x6B, 60 + 0x6C, 12, 60 + 0x6C + 120, 14);
    expected.extend(&data);
    expected.push(0);
    expected.extend(relocations(&[
        (12, 2),
        (28, 3),
        (32, 4),
        (36, 5),
        (40, 10),
        (56, 6),
        (44, 11),
        (60, 7),
        (48, 12),
        (64, 8),
        (52, 13),
        (68, 9),
    ]));
    // The long names as exported, then those of the import library.
    let names = [
        "_DllGetVersion",
        "__IMPORT_DESCRIPTOR_p",
        "__NULL_IMPORT_DESCRIPTOR",
        "\x7fp_NULL_THUNK_DATA",
    ];
    expected.extend(short("@comp.id", 0x0004_20FF, 0xFFFF, 3));
    expected.extend(short(".edata", 0, 1, 3));
    expected.extend(short("szName", 0x50, 1, 3));
    expected.extend(short("rgpv", 0x28, 1, 3));
    expected.extend(short("rgszName", 0x38, 1, 3));
    expected.extend(short("rgwOrd", 0x48, 1, 3));
    expected.extend(short("$N00002", 0x58, 1, 3));
    expected.extend(short("$N00003", 0x66, 1, 3));
    expected.extend(short("$N00004", 0x69, 1, 3));
    expected.extend(short("$N00001", 0x56, 1, 3));
    expected.extend(short("?q", 0, 0, 2));
    expected.extend(long(4, 0, 0, 2));
    expected.extend(short("__u", 0, 0, 2));
    expected.extend(short("_b", 0, 0, 2));
    let strings: Vec<u8> = names.iter().flat_map(|n| n.bytes().chain([0])).collect();
    expected.extend(words(&[4 + strings.len() as u32]));
    expected.extend(strings);
    assert_eq!(out, expected);
}

#[test]
fn equal_names_and_an_odd_size() {
    // `?a`, `_a` and `a` are all exported as `a`; the exchange sort leaves equal names where
    // they are.
    let out = file("-export:a -export:_a -export:?a");
    let mut data = directory(3);
    data.extend(words(&[0; 6]));
    data.extend(shorts(&[0, 1, 2]));
    data.extend(b"p.dll\0a\0a\0a\0");
    assert_eq!(data.len(), 0x52);
    assert_eq!(out[60..60 + 0x52], data[..]);
    assert_eq!(
        out[..60],
        headers(0x52, 60 + 0x52, 10, 60 + 0x52 + 100, 12)[..]
    );

    // One name of odd length: the byte after the data is not part of the section.
    let out = file("-export:ab");
    let mut data = directory(1);
    data.extend(words(&[0; 2]));
    data.extend(shorts(&[0]));
    data.extend(b"p.dll\0ab\0");
    assert_eq!(data.len(), 0x3B);
    assert_eq!(
        out[..60],
        headers(0x3B, 60 + 0x3C, 6, 60 + 0x3C + 60, 8)[..]
    );
    assert_eq!(out[60..60 + 0x3B], data[..]);
    assert_eq!(out[60 + 0x3B], 0);
}

#[test]
fn a_name_with_an_at_sign_is_exported_whole() {
    let out = file("-export:_h -export:_f@4 -export:?g@@3HA");
    let mut data = directory(3);
    data.extend(words(&[0; 6]));
    data.extend(shorts(&[0, 1, 2]));
    data.extend(b"p.dll\0?g@@3HA\0_f@4\0h\0");
    assert_eq!(out[60..60 + data.len()], data[..]);
}

#[test]
fn an_output_name_without_an_extension_is_recorded_as_a_dll() {
    let named = |name: &str| {
        let mut options = dll_options();
        options.output_name = name.into();
        export_file(&options, &[input("-export:f")])
            .unwrap()
            .unwrap()
    };
    assert_eq!(named("p"), file("-export:f"));
    // A final dot is an extension of its own.
    let out = named("p.");
    let mut data = directory(1);
    data.extend(words(&[0; 2]));
    data.extend(shorts(&[0]));
    data.extend(b"p.\0f\0");
    assert_eq!(out[60..60 + data.len()], data[..]);
}

#[test]
fn an_exchange_that_moves_an_equal_name() {
    // Table order ?b, _a, _b: names b, a, b. Sorting exchanges the first `b` with `a`.
    let out = file("-export:?b -export:a -export:b");
    let data_len = 0x52;
    assert_eq!(out[60 + 0x40..60 + 0x46], shorts(&[1, 0, 2])[..]);
    let symbols = 60 + data_len + 100;
    let mut labels = short("$N00002", 0x4E, 1, 3);
    labels.extend(short("$N00001", 0x4C, 1, 3));
    labels.extend(short("$N00003", 0x50, 1, 3));
    assert_eq!(out[symbols + 6 * 18..symbols + 9 * 18], labels[..]);
}

#[test]
fn more_relocations_than_the_header_counts() {
    let count: u32 = 32766;
    let directives: String = (0..count).map(|i| format!("-export:f{i:05} ")).collect();
    let out = file(&directives);
    let records = 4 + 2 * count + 1;
    assert_eq!(out[52..54], shorts(&[0xFFFF])[..]);
    assert_eq!(out[56..60], words(&[0x4100_0040])[..]);
    let at = u32::from_le_bytes(out[44..48].try_into().unwrap()) as usize;
    let mut first = words(&[records, 0]);
    first.extend(shorts(&[0]));
    first.extend(relocations(&[(12, 2)]));
    assert_eq!(out[at..at + 20], first[..]);
    assert_eq!(out[8..12], words(&[at as u32 + 10 * records])[..]);
}

#[test]
#[should_panic(expected = "export a name the import library defines itself: __NULL_IMPORT")]
fn a_name_of_the_import_library() {
    file("-export:__NULL_IMPORT_DESCRIPTOR");
}

#[test]
#[should_panic(expected = "CodeView debug information into the export file")]
fn with_debug_information() {
    let mut options = dll_options();
    options.debug_info = true;
    let _ = export_file(&options, &[]);
}
