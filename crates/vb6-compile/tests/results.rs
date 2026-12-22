//! `Function` and `Property Get`: how each result type is laid out and released.

mod common;

use common::*;

/// The end of `.text` for one procedure without locals besides its result: the code, the
/// descriptor, the table released with the frame and the empty statement table.
fn tail(code: &str, parameters: u8, frame: u8, table: &str) -> Vec<u8> {
    let code = hex(code);
    let table = hex(table);
    let padded = code.len().next_multiple_of(4);
    let mut all = code;
    all.resize(padded, 0);
    all.extend([0, 0, 0, 0]);
    all.extend([parameters, 0, frame, 0]);
    all.extend([padded as u8, 0]);
    all.extend([(0x18 + table.len().next_multiple_of(4)) as u8, 0]);
    all.extend([0; 12]);
    all.extend(&table);
    all.resize(all.len().next_multiple_of(4), 0);
    all.extend(hex("0c 00 00 00 00 00 00 00 00 00 00 00"));
    all
}

fn check(text: &str, expected: Vec<u8>) {
    let source = parse("Module1", text);
    let object = read(&compile(project(vec![source.module()])).unwrap());
    let section = object.section(".text");
    let start = section.data.len() - expected.len();
    assert_eq!(section.data[start..], expected[..], "{text}");
}

fn function(result: &str) -> String {
    format!("Function F() As {result}\nEnd Function\n")
}

const NOTHING_TO_RELEASE: &str = "0c 00 00 00 00 00 00 00 00 00 00 00";

#[test]
fn a_byte_result() {
    check(&function("Byte"), tail("fc cc", 4, 4, NOTHING_TO_RELEASE));
}

#[test]
fn an_integer_or_boolean_result() {
    for result in ["Integer", "Boolean"] {
        check(&function(result), tail("15", 4, 4, NOTHING_TO_RELEASE));
    }
}

#[test]
fn a_long_result() {
    check(&function("Long"), tail("14", 4, 4, NOTHING_TO_RELEASE));
}

#[test]
fn a_single_result() {
    check(&function("Single"), tail("16", 4, 4, NOTHING_TO_RELEASE));
}

#[test]
fn a_double_or_date_result() {
    for result in ["Double", "Date"] {
        check(&function(result), tail("17", 4, 8, NOTHING_TO_RELEASE));
    }
}

#[test]
fn a_currency_result() {
    check(&function("Currency"), tail("18", 4, 8, NOTHING_TO_RELEASE));
}

#[test]
fn a_string_result_is_listed_as_the_result() {
    let table = "10 00 00 00 00 00 01 00 00 00 00 01 | 78 ff 01 00";
    check(&function("String"), tail("14", 4, 4, table));
}

#[test]
fn a_variant_result_is_listed_as_the_result() {
    let table = "10 00 00 00 00 00 01 00 00 00 00 01 | 6c ff 02 00";
    check(&function("Variant"), tail("fd 95 10 00", 8, 0x10, table));
}

#[test]
fn an_object_result_is_listed_as_the_result() {
    let table = "10 00 00 00 00 00 01 00 00 00 00 01 | 78 ff 03 00";
    check(&function("Object"), tail("14", 4, 4, table));
}

#[test]
fn a_property_get_returns_like_a_function() {
    let table = "10 00 00 00 00 00 01 00 00 00 00 01 | 78 ff 01 00";
    check("Property Get P() As String\nEnd Property\n", tail("14", 4, 4, table));
}

#[test]
fn the_result_is_listed_ahead_of_the_locals() {
    let text = "Function F() As String\n    Dim a As Object\nEnd Function\n";
    let table = "14 00 00 00 00 00 02 00 00 00 00 01 | 78 ff 01 00 | 74 ff 03 00";
    check(text, tail("14", 4, 8, table));
}
