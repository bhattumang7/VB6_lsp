//! Procedures whose frames hold temporaries, and which of them are released.

mod common;

use common::*;

/// Checks that `.text` ends with the two release tables of the one procedure of `body`: that of
/// what lives as long as the frame, and that of what a statement is done with.
fn tables(body: &str, frame: &str, statement: &str) {
    let text = format!("Sub S()\n{body}\nEnd Sub\n");
    let source = parse("Module1", &text);
    let object = read(&compile(project(vec![source.module()])).unwrap());
    let mut expected = hex(frame);
    expected.resize(expected.len().next_multiple_of(4), 0);
    expected.extend(hex(statement));
    expected.resize(expected.len().next_multiple_of(4), 0);
    let section = &object.section(".text").data;
    assert_eq!(section[section.len() - expected.len()..], expected[..], "{body}");
}

const NOTHING: &str = "0c 00 00 00 00 00 00 00 00 00 00 00";

#[test]
fn a_string_of_a_statement_is_listed_in_the_second_table() {
    tables(
        "Dim a As String\nDim b As String\na = a & b & a",
        "14 00 00 00 00 00 02 00 00 00 00 00 | 78 ff 01 00 | 74 ff 01 00",
        "10 00 00 00 00 00 01 00 00 00 00 00 | 70 ff 01 00",
    );
}

#[test]
fn loop_limits_own_nothing() {
    tables("Dim i As Long\nFor i = 1 To 2\nNext", NOTHING, NOTHING);
}

#[test]
fn select_subjects_of_numbers_own_nothing() {
    for name in ["Integer", "Long", "Double"] {
        let body = format!("Dim d As {name}\nSelect Case d\nCase 1\nEnd Select");
        tables(&body, NOTHING, NOTHING);
    }
}

#[test]
fn a_variant_holding_a_number_owns_nothing() {
    tables(
        "Dim v As Variant\nv = 1",
        "10 00 00 00 00 00 01 00 00 00 00 00 | 6c ff 02 00",
        NOTHING,
    );
}
