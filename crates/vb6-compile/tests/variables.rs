//! Arrays and records, in a procedure and at module level.

mod common;

use common::*;
use vb6_codegen::LowerErrorKind;
use vb6_compile::*;

/// A table releasing one entry: `length` in all, of which `initialised` entries are prepared on
/// entry to the procedure.
fn table(initialised: u8, entry: &str) -> Vec<u8> {
    let entry = hex(entry);
    let length = 0x0C + entry.len();
    let mut table = vec![length as u8, 0, 0, 0, initialised, 0, 1, 0, 0, 0, 0, 0];
    table.extend(entry);
    table
}

fn empty() -> Vec<u8> {
    hex("0c 00 00 00 00 00 00 00 00 00 00 00")
}

/// The end of `.text` for a `Sub` whose only statements are declarations.
fn check(text: &str, frame: u8, released: Vec<u8>) {
    let source = parse("Module1", text);
    let object = read(&compile(project(vec![source.module()])).unwrap());
    let mut expected = hex("14 00 00 00 | 00 00 00 00 | 04 00");
    expected.extend([frame, 0, 4, 0]);
    expected.extend([(0x18 + released.len().next_multiple_of(4)) as u8, 0]);
    expected.extend([0; 12]);
    expected.extend(&released);
    expected.resize(expected.len().next_multiple_of(4), 0);
    expected.extend(empty());
    let section = &object.section(".text").data;
    assert_eq!(section[section.len() - expected.len()..], expected[..], "{text}");
}

fn local(declaration: &str) -> String {
    format!("Sub S()\n    Dim {declaration}\nEnd Sub\n")
}

/// The entry of a one-dimensional fixed array at `offset`: the flag word, the element's flags,
/// the descriptor it starts with and the element's type code.
fn fixed(offset: &str, element: &str, features: &str, size: &str, bounds: &str, code: &str) -> String {
    format!(
        "{offset} 05 00 | 00 00 00 00 | {element} 00 00 00 00 00 00 \
         | 01 00 {features} {size} 00 00 00 00 00 00 00 00 00 00 00 {bounds} | {code} 00 00 00"
    )
}

#[test]
fn a_fixed_array_of_numbers() {
    let entry = fixed("64 ff", "00 00", "96 00", "04", "04 00 00 00 00 00 00 00", "03");
    check(&local("a(3) As Long"), 0x1C, table(1, &entry));
}

#[test]
fn the_type_code_and_size_follow_the_element_type() {
    for (name, size, code) in [
        ("Byte", "01", "11"),
        ("Boolean", "02", "0b"),
        ("Integer", "02", "02"),
        ("Single", "04", "04"),
        ("Double", "08", "05"),
        ("Currency", "08", "06"),
        ("Date", "08", "07"),
    ] {
        let entry = fixed("64 ff", "00 00", "96 00", size, "02 00 00 00 05 00 00 00", code);
        check(&local(&format!("a(5 To 6) As {name}")), 0x1C, table(1, &entry));
    }
}

#[test]
fn a_fixed_array_of_strings() {
    let entry = fixed("64 ff", "01 00", "96 01", "04", "02 00 00 00 ff ff ff ff", "08");
    check(&local("a(-1 To 0) As String"), 0x1C, table(1, &entry));
}

#[test]
fn a_fixed_array_of_variants() {
    let entry = fixed("64 ff", "02 00", "96 08", "10", "01 00 00 00 00 00 00 00", "0c");
    check(&local("a(0) As Variant"), 0x1C, table(1, &entry));
}

#[test]
fn a_dynamic_array_has_a_short_entry_naming_its_elements() {
    for (name, element) in [("Long", 0), ("String", 1), ("Variant", 2), ("Object", 3)] {
        let entry = format!("78 ff 05 01 00 00 00 00 {element:02x} 00");
        check(&local(&format!("a() As {name}")), 4, table(0, &entry));
    }
}

#[test]
fn a_dynamic_array_of_plain_records() {
    let entry = "78 ff 05 01 00 00 00 00 00 00";
    let record = "Type T\n    x As Long\nEnd Type\nSub S()\n    Dim a() As T\nEnd Sub\n";
    check(record, 4, table(0, entry));
}

#[test]
fn a_record_of_numbers_needs_no_entry() {
    let text = "Type T\n    x As Long\n    y As Long\nEnd Type\nSub S()\n    Dim v As T\nEnd Sub\n";
    check(text, 8, empty());
}

#[test]
fn an_array_result_is_listed_as_the_result() {
    let source = parse("Module1", "Function F() As Long()\nEnd Function\n");
    let object = read(&compile(project(vec![source.module()])).unwrap());
    let mut expected = hex("14 00 00 00 | 00 00 00 00 | 04 00 04 00 04 00 30 00");
    expected.extend([0; 12]);
    expected.extend(hex("16 00 00 00 00 00 01 00 00 00 00 01 | 78 ff 05 01 00 00 00 00 00 00"));
    expected.extend(hex("00 00"));
    expected.extend(empty());
    let section = &object.section(".text").data;
    assert_eq!(section[section.len() - expected.len()..], expected[..]);
}

/// The data description of a module of `text`, which must be somewhere in `.text`.
fn described(text: &str, expected: &str) {
    let source = parse("Module1", text);
    let object = read(&compile(project(vec![source.module()])).unwrap());
    let expected = hex(expected);
    let section = &object.section(".text").data;
    assert!(
        section.windows(expected.len()).any(|window| window == expected),
        "{text}: {section:02x?}"
    );
}

#[test]
fn a_fixed_array_at_module_level() {
    let entry = fixed("04 00", "00 00", "96 00", "04", "04 00 00 00 00 00 00 00", "03");
    let expected = format!("38 00 20 00 01 00 01 00 00 00 00 00 {entry}");
    described("Dim a(3) As Long\n", &expected);
}

#[test]
fn a_dynamic_array_and_a_record_at_module_level() {
    let text = "Type T\n    x As Long\nEnd Type\nDim v As T\nDim a() As String\n";
    described(text, "16 00 0c 00 00 00 01 00 00 00 00 00 | 04 00 05 01 00 00 00 00 01 00");
}

fn refused(text: &str) -> Unsupported {
    let source = parse("Module1", text);
    match compile(project(vec![source.module()])) {
        Err(CompileError::Unsupported(part)) => part,
        other => panic!("{text}: {other:?}"),
    }
}

fn module() -> String {
    "Module1".to_owned()
}

#[test]
fn a_fixed_array_lists_its_dimensions_from_the_last_to_the_first() {
    // 2 by 3 by 4 elements: three bound pairs, last dimension first.
    let entry = fixed(
        "54 ff",
        "00 00",
        "96 00",
        "04",
        "04 00 00 00 07 00 00 00 03 00 00 00 ff ff ff ff 02 00 00 00 00 00 00 00",
        "03",
    )
    .replacen("| 01 00", "| 03 00", 1);
    check(&local("a(1, -1 To 1, 7 To 10) As Long"), 0x2C, table(1, &entry));
}

#[test]
fn every_dimension_counts_towards_the_size_of_a_fixed_array() {
    let source = parse("Module1", "Dim a(7, 8188) As Byte\n");
    assert!(compile(project(vec![source.module()])).is_ok());
    // Two bytes over, then a count that is too large before its last dimension.
    for text in ["Dim a(1, 32756) As Byte\n", "Dim a(255, 255, 255) As Byte\n"] {
        assert_eq!(refused(text), Unsupported::ArrayTooLarge { module: module() });
    }
}

#[test]
fn a_fixed_array_of_fixed_length_strings() {
    // Five characters take ten bytes; the element's type code follows the descriptor.
    let entry = fixed("04 00", "00 00", "96 00", "0a", "02 00 00 00 00 00 00 00", "20");
    let expected = format!("38 00 20 00 01 00 01 00 00 00 00 00 {entry}");
    described("Dim a(1) As String * 5\n", &expected);
}

#[test]
fn a_dynamic_array_of_fixed_length_strings() {
    described(
        "Dim a() As String * 5\n",
        "16 00 08 00 00 00 01 00 00 00 00 00 | 00 00 05 01 00 00 00 00 00 00",
    );
}

#[test]
fn a_local_array_of_fixed_length_strings_is_refused() {
    for text in ["a() As String * 5", "a(1) As String * 5"] {
        let text = local(text);
        let source = parse("Module1", &text);
        match compile(project(vec![source.module()])) {
            Err(CompileError::Lower { module: name, error }) => {
                assert_eq!((name, error.kind), (module(), LowerErrorKind::UnsupportedType), "{text}");
            }
            other => panic!("{text}: {other:?}"),
        }
    }
}

#[test]
fn a_fixed_array_of_fixed_length_strings_is_limited_in_bytes() {
    // 3276 elements of 20 bytes are 65,520.
    let source = parse("Module1", "Dim a(3274) As String * 10\n");
    assert!(compile(project(vec![source.module()])).is_ok());
    assert_eq!(refused("Dim a(3276) As String * 10\n"), Unsupported::ArrayTooLarge {
        module: module()
    });
}

#[test]
fn a_fixed_array_may_take_at_most_0xffe8_bytes() {
    let source = parse("Module1", "Dim a(65511) As Byte\n");
    assert!(compile(project(vec![source.module()])).is_ok());
    for text in ["Dim a(65512) As Byte\n", "Dim a(16378) As Long\n"] {
        assert_eq!(refused(text), Unsupported::ArrayTooLarge { module: module() });
    }
}
#[test]
fn a_local_fixed_array_of_objects_leads_to_the_interface_of_its_elements() {
    let text = local("a(3) As Object");
    let source = parse("Module1", &text);
    let object = read(&compile(project(vec![source.module()])).unwrap());
    let section = object.section(".text");
    // The frame holds the interface id, 16 bytes, below the 24 bytes of the descriptor.
    let header = hex("14 00 00 00 00 00 00 00 04 00 28 00 04 00");
    let found = section.data.windows(header.len()).filter(|bytes| *bytes == header).count();
    assert_eq!(found, 1, "{:02x?}", section.data);
    // The descriptor ends in a pointer to the interface id, in place of a type code.
    let expected = hex(
        "38 00 00 00 01 00 01 00 00 00 00 00 \
         | 64 ff 05 00 | 00 00 00 00 | 03 00 00 00 00 00 00 00 \
         | 01 00 56 04 04 00 00 00 00 00 00 00 00 00 00 00 04 00 00 00 00 00 00 00 | 00 00 00 00",
    );
    let pointer = expected.len() - 4..expected.len();
    let found: Vec<usize> = (0..=section.data.len() - expected.len())
        .filter(|&at| {
            (0..expected.len()).all(|i| pointer.contains(&i) || section.data[at + i] == expected[i])
        })
        .collect();
    assert_eq!(found.len(), 1, "{:02x?}", section.data);
    let at = found[0] + pointer.start;
    assert!(section.relocations.iter().any(|(offset, ..)| *offset == at as u32));
    let interface = hex("00 04 02 00 00 00 00 00 c0 00 00 00 00 00 00 46");
    let ids = section.data.windows(16).filter(|bytes| *bytes == interface).count();
    assert_eq!(ids, 1, "{:02x?}", section.data);
}

/// The entry of a one-dimensional fixed array of records that release nothing: no type code
/// follows the descriptor.
fn records(offset: &str, size: &str, elements: &str) -> String {
    format!(
        "{offset} 05 00 | 00 00 00 00 | 00 00 00 00 00 00 00 00 \
         | 01 00 16 00 {size} 00 00 00 00 00 00 00 00 00 00 00 {elements} 00 00 00 00 00 00 00"
    )
}

#[test]
fn a_fixed_array_of_records_at_module_level_gives_their_size_alone() {
    let entry = records("04 00", "08", "02");
    let expected = format!("34 00 20 00 01 00 01 00 00 00 00 00 {entry}");
    described("Type T\n    x As Long\n    y As Integer\nEnd Type\nDim a(1) As T\n", &expected);
}

#[test]
fn a_local_fixed_array_of_plain_records_is_listed_like_one_of_numbers() {
    let text = "Type T\n    x As Long\nEnd Type\nSub S()\n    Dim a(3) As T\nEnd Sub\n";
    check(text, 0x1C, table(1, &records("64 ff", "04", "04")));
}

#[test]
fn a_fixed_array_of_records_holding_strings_leads_to_their_layout() {
    let text = "Type T\n    s As String\nEnd Type\nDim a(1) As T\n";
    let source = parse("Module1", text);
    let object = read(&compile(project(vec![source.module()])).unwrap());
    let section = object.section(".text");
    // The layout stands at the pointer; the rest of the entry is fixed.
    let expected = hex(
        "44 00 20 00 01 00 01 00 00 00 00 00 \
         | 04 00 05 20 00 00 ff ff 69 20 00 00 00 00 00 00 \
         | 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 \
         | 01 00 16 00 04 00 00 00 00 00 00 00 00 00 00 00 02 00 00 00 00 00 00 00",
    );
    let pointer = 0x18..0x1C;
    let found: Vec<usize> = (0..=section.data.len() - expected.len())
        .filter(|&at| {
            (0..expected.len()).all(|i| pointer.contains(&i) || section.data[at + i] == expected[i])
        })
        .collect();
    assert_eq!(found.len(), 1, "{:02x?}", section.data);
    let at = (found[0] + pointer.start) as u32;
    assert!(section.relocations.iter().any(|(offset, ..)| *offset == at));
}

#[test]
fn a_fixed_array_of_an_enumeration_has_the_code_of_a_declared_type() {
    let entry = fixed("04 00", "00 00", "96 00", "04", "02 00 00 00 00 00 00 00", "1d");
    let expected = format!("38 00 20 00 01 00 01 00 00 00 00 00 {entry}");
    described("Enum E\n    one\nEnd Enum\nDim a(1) As E\n", &expected);
}
