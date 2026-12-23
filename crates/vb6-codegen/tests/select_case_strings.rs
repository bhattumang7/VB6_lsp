//! What a `Select Case` subject or clause makes from strings is kept in
//! temporaries: the subject's are released once it is stored, a clause's once
//! the clause has been tested, before its branch.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

/// The code of `S`, which has the `String`s `a`, `b` and `c` at -88, -8C and
/// -90, the `Long` `n` at -94, and holds its subject at -98; `F` returns a
/// `String`.
fn code(body: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "Function F() As String\nEnd Function\nSub S()\nDim a As String\nDim b As String\n\
         Dim c As String\nDim n As Long\n{body}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    match lowered.result.as_ref().err() {
        Some(error) => Err(*error),
        None => Ok(lowered.module().procs[1].code.clone()),
    }
}

#[track_caller]
fn check(body: &str, expected: &str) {
    assert_eq!(code(body), Ok(bytes(expected)), "{body}");
}

/// `a` copied into the subject's temporary, and the subject loaded.
const SUBJECT_A: &str = "6c 78 ff 43 68 ff 6c 68 ff";

#[test]
fn a_computed_subject_is_moved_into_its_temporary() {
    check(
        "Select Case a & b\nCase a\nEnd Select",
        "6c 78 ff 6c 74 ff 2a 31 68 ff 6c 68 ff 6c 78 ff fb 30 1c 15 00 14",
    );
    check("Select Case CStr(n)\nEnd Select", "6c 6c ff fb fe 31 68 ff 14");
    check(
        "Select Case F()\nCase a\nEnd Select",
        "0b 00 00 00 00 31 68 ff 6c 68 ff 6c 78 ff fb 30 1c 13 00 14",
    );
}

/// What the subject needs is taken ahead of the temporary that holds it.
#[test]
fn what_the_subject_needs_is_released_after_the_store() {
    check(
        "Select Case a & b & c\nEnd Select",
        "6c 78 ff 6c 74 ff 2a 23 68 ff 6c 70 ff 2a 31 64 ff 2f 68 ff 14",
    );
    check(
        "Select Case Len(a & b)\nCase 1\nEnd Select",
        "6c 78 ff 6c 74 ff 2a 23 68 ff 4a 71 64 ff 2f 68 ff \
         6c 64 ff f5 01 00 00 00 c7 1c 1d 00 14",
    );
}

#[test]
fn a_clause_releases_what_its_number_is_computed_from() {
    check(
        "Select Case n\nCase Len(a & b)\nEnd Select",
        "6c 6c ff 71 68 ff 6c 68 ff 6c 78 ff 6c 74 ff 2a 23 64 ff 4a c7 2f 64 ff 1c 1b 00 14",
    );
}

#[test]
fn a_number_in_a_string_select_is_converted_and_kept() {
    check(
        "Select Case a\nCase 1\nEnd Select",
        &format!("{SUBJECT_A} f4 01 fb fd 23 64 ff fb 30 2f 64 ff 1c 18 00 14"),
    );
}

#[test]
fn a_string_call_in_a_clause_is_kept() {
    check(
        "Select Case a\nCase F\nEnd Select",
        &format!("{SUBJECT_A} 0b 00 00 00 00 23 64 ff fb 30 2f 64 ff 1c 19 00 14"),
    );
    check(
        "Select Case a\nCase F() & a\nEnd Select",
        &format!(
            "{SUBJECT_A} 0b 00 00 00 00 23 64 ff 6c 78 ff 2a 23 60 ff \
             fb 30 32 04 00 64 ff 60 ff 1c 24 00 14"
        ),
    );
}

/// The upper end of a range is kept and released ahead of the lower one.
#[test]
fn a_range_keeps_its_upper_end_first() {
    check(
        "Select Case a\nCase b & c To CStr(n)\nEnd Select",
        &format!(
            "{SUBJECT_A} 6c 74 ff 6c 70 ff 2a 23 60 ff 6c 6c ff fb fe 23 64 ff \
             fb 8b 32 04 00 64 ff 60 ff 1c 27 00 14"
        ),
    );
}

#[test]
fn each_clause_of_a_case_releases_its_own() {
    check(
        "Select Case a\nCase a & b & c To c & b & a, Is > F()\nCase Else\nEnd Select",
        &format!(
            "{SUBJECT_A} 6c 78 ff 6c 74 ff 2a 23 64 ff 6c 70 ff 2a 23 58 ff \
             6c 70 ff 6c 74 ff 2a 23 60 ff 6c 78 ff 2a 23 5c ff \
             fb 8b 32 08 00 64 ff 60 ff 5c ff 58 ff 1d 4e 00 \
             6c 68 ff 0b 00 00 00 00 23 54 ff fb 71 2f 54 ff 1c 51 00 1e 51 00 14"
        ),
    );
}

#[test]
fn unimplemented_string_select_values_are_refused() {
    assert_eq!(
        code("Select Case n\nCase F()\nEnd Select"),
        Err(LowerErrorKind::UnsupportedNode)
    );
    for body in [
        "Dim v As Variant\nSelect Case a\nCase v + 1\nEnd Select",
        "Dim f As String * 4\nSelect Case a\nCase f\nEnd Select",
        "Dim f As String * 4\nSelect Case f\nEnd Select",
    ] {
        assert_eq!(code(body), Err(LowerErrorKind::UnsupportedType), "{body}");
    }
}

/// A `Variant` variable is converted to a new string, as a number is.
#[test]
fn a_variant_variable_in_a_string_select_is_converted_and_kept() {
    check(
        "Dim v As Variant\nSelect Case a\nCase v\nEnd Select",
        "6c 78 ff 43 58 ff 6c 58 ff 04 5c ff fc 02 23 54 ff fb 30 2f 54 ff 1c 19 00 14",
    );
}
