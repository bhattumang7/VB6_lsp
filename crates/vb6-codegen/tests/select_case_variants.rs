//! A `Select Case` of a `Variant`: the subject is held in a `Variant`
//! temporary, every value of a clause is compared with it as a `Variant`, and
//! what a clause makes is released once it has been tested.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

fn source(header: &str, body: &str) -> String {
    format!(
        "{header}Function F() As Variant\nEnd Function\nSub S()\nDim v As Variant\n\
         Dim w As Variant\nDim s As String\nDim n As Long\n{body}\nEnd Sub\n"
    )
}

fn code(header: &str, body: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let lowered = lower(&source(header, body));
    match lowered.result.as_ref().err() {
        Some(error) => Err(*error),
        None => Ok(lowered.module().procs[1].code.clone()),
    }
}

#[track_caller]
fn check(body: &str, expected: &str) {
    assert_eq!(code("", body), Ok(bytes(expected)), "{body}");
}

/// `v` copied into the subject's temporary.
const SUBJECT_V: &str = "04 6c ff fd 00 44 ff";

#[track_caller]
fn check_v(clause: &str, expected: &str) {
    let body = format!("Select Case v\n{clause}\nEnd Select");
    check(&body, &format!("{SUBJECT_V} {expected}"));
}

#[test]
fn a_constant_is_compared_as_a_variant() {
    check_v("Case 1", "04 44 ff 28 34 ff 01 00 fb 33 1c 14 00 14");
    check_v("Case True", "04 44 ff 63 34 ff fb 33 1c 12 00 14");
    check_v(
        "Case Null, 2.5\nCase Else\nn = 1",
        "04 44 ff fc 64 34 ff fb 33 1d 27 00 04 44 ff fe c4 24 ff 00 00 00 00 00 00 04 40 \
         fb 33 1c 2a 00 1e 32 00 f5 01 00 00 00 71 54 ff 14",
    );
}

#[test]
fn a_variable_and_a_converted_number_are_compared_as_variants() {
    check_v("Case w", "04 44 ff 04 5c ff fb 33 1c 12 00 14");
    check_v("Case n", "04 44 ff 6c 54 ff fd 69 34 ff fb 33 1c 16 00 14");
}

#[test]
fn a_comparison_and_a_range_have_their_own_tests() {
    check_v("Case Is > 2", "04 44 ff 28 34 ff 02 00 fb 74 1c 14 00 14");
    check_v("Case 1 To 5", "04 44 ff 28 24 ff 01 00 28 34 ff 05 00 fb 8a 1c 19 00 14");
}

/// The upper end of a range is made a `Variant` before the lower one, so has
/// the first temporary.
#[test]
fn the_upper_end_of_a_range_is_converted_first() {
    check_v("Case s To \"z\"", "04 44 ff 6c 58 ff 46 24 ff 3a 34 ff 00 00 fb 8a 1c 1a 00 14");
}

#[test]
fn what_a_clause_makes_is_released_after_its_test() {
    check_v("Case w + 1", "04 44 ff 04 5c ff 28 34 ff 01 00 fb 94 24 ff fb 33 35 24 ff 1c 1e 00 14");
    check_v("Case s & \"a\"", "04 44 ff 6c 58 ff 1b 00 00 2a 46 34 ff fb 33 35 34 ff 1c 1c 00 14");
    check_v("Case CStr(n)", "04 44 ff 6c 54 ff fb fe 46 34 ff fb 33 35 34 ff 1c 1a 00 14");
    check_v(
        "Case n > 1",
        "04 44 ff 6c 54 ff f5 01 00 00 00 db fd f8 34 ff fb 33 35 34 ff 1c 1f 00 14",
    );
    check_v(
        "Case w + 1 To w & v",
        "04 44 ff 04 5c ff 28 34 ff 01 00 fb 94 24 ff 04 5c ff 04 6c ff fb ef 14 ff fb 8a \
         36 04 00 14 ff 24 ff 1c 2c 00 14",
    );
}

/// A computed subject is moved into its temporary, which is taken after the
/// one the value is computed in.
#[test]
fn a_computed_subject_is_moved_into_its_temporary() {
    check(
        "Select Case v + w\nCase 1, w\nEnd Select",
        "04 6c ff 04 5c ff fb 94 44 ff fc f6 34 ff 04 34 ff 28 24 ff 01 00 fb 33 1d 26 00 \
         04 34 ff 04 5c ff fb 33 1c 26 00 14",
    );
    check(
        "Select Case F()\nCase 1\nEnd Select",
        "04 44 ff 0a 00 00 04 00 04 44 ff fc f6 34 ff 04 34 ff 28 24 ff 01 00 fb 33 1c 1c 00 14",
    );
    check(
        "Select Case v & w\nCase Empty\nEnd Select",
        "04 6c ff 04 5c ff fb ef 44 ff fc f6 34 ff 04 34 ff fc 67 24 ff fb 33 1c 1a 00 14",
    );
}

#[test]
fn a_text_comparing_module_compares_as_text() {
    let body = "Select Case v\nCase w\nCase 1 To 5\nEnd Select";
    let expected = |equals: &str, range: &str| {
        Ok(bytes(&format!(
            "{SUBJECT_V} 04 44 ff 04 5c ff fb {equals} 1c 15 00 1e 27 00 \
             04 44 ff 28 24 ff 01 00 28 34 ff 05 00 fb {range} 1c 27 00 14"
        )))
    };
    assert_eq!(code("Option Compare Text\n", body), expected("34", "8c"));
    assert_eq!(code("", body), expected("33", "8a"));
}

/// An element, a `Static` or module variable and a record field are copied into
/// the subject's temporary as a local variable is.
#[test]
fn every_place_is_copied_into_the_temporary() {
    assert_eq!(
        code("", "Dim a(3) As Variant\nSelect Case a(1)\nEnd Select"),
        Ok(bytes("f5 01 00 00 00 04 3c ff 40 fd 00 28 ff 14"))
    );
    assert_eq!(
        code("", "Static t As Variant\nSelect Case t\nCase t\nEnd Select"),
        Ok(bytes(
            "5f 08 00 04 00 06 00 00 fd 00 44 ff 04 44 ff 5f 08 00 04 00 06 00 00 fb 33 1c 1c 00 14"
        ))
    );
    assert_eq!(
        code("Private m As Variant\n", "Select Case m\nEnd Select"),
        Ok(bytes("07 08 00 00 00 fd 00 44 ff 14"))
    );
    assert_eq!(
        code("Type R\nx As Variant\nEnd Type\n", "Dim r As R\nSelect Case r.x\nEnd Select"),
        Ok(bytes("04 44 ff fd 00 34 ff 14"))
    );
}

/// What the subject needs on the way is released after it has been moved.
#[test]
fn what_a_computed_subject_needs_is_released_after_the_move() {
    check(
        "Select Case v & w & v\nEnd Select",
        "04 6c ff 04 5c ff fb ef 44 ff 04 6c ff fb ef 34 ff fc f6 24 ff 35 44 ff 14",
    );
}

#[test]
fn values_not_compared_yet_are_refused() {
    for body in ["Select Case (v)\nEnd Select", "Select Case v\nCase (w)\nEnd Select"] {
        assert_eq!(code("", body), Err(LowerErrorKind::UnsupportedNode), "{body}");
    }
}
