//! The strings made while a condition is computed are kept in temporaries and
//! released once it has its value, before the branch that tests it.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

/// The code of `S`, which has the `String`s `a`, `b` and `c` at -88, -8C and
/// -90 and the `Long` `n` at -94; `F` returns a `String`.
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

/// `a & b`, kept at -98.
const A_AND_B: &str = "6c 78 ff 6c 74 ff 2a 23 68 ff";

#[test]
fn a_join_in_an_if_is_released_before_the_branch() {
    check("If a = b Then\nEnd If", "6c 78 ff 6c 74 ff fb 30 1c 0b 00 14");
    check(
        "If a & b = c Then\nEnd If",
        &format!("{A_AND_B} 6c 70 ff fb 30 2f 68 ff 1c 15 00 14"),
    );
    check(
        "If c <> (a & b) Then\nEnd If",
        "6c 70 ff 6c 78 ff 6c 74 ff 2a 23 68 ff fb 3d 2f 68 ff 1c 15 00 14",
    );
}

/// What the parts of both sides need comes ahead of the two sides' own.
#[test]
fn the_parts_of_both_sides_are_kept_before_the_sides() {
    check(
        "If a & b & c = c & b & a Then\nEnd If",
        "6c 78 ff 6c 74 ff 2a 23 68 ff 6c 70 ff 2a 23 60 ff \
         6c 70 ff 6c 74 ff 2a 23 64 ff 6c 78 ff 2a 23 5c ff \
         fb 30 32 08 00 68 ff 64 ff 60 ff 5c ff 1c 32 00 14",
    );
}

#[test]
fn each_condition_releases_its_own_and_the_next_statement_takes_them_again() {
    check(
        "If a & b = c Then\nElseIf a & c = b Then\nb = a & b & c\nElse\nEnd If",
        &format!(
            "{A_AND_B} 6c 70 ff fb 30 2f 68 ff 1c 18 00 1e 44 00 \
             6c 78 ff 6c 70 ff 2a 23 68 ff 6c 74 ff fb 30 2f 68 ff 1c 44 00 \
             {A_AND_B} 6c 70 ff 2a 31 74 ff 2f 68 ff 1e 44 00 14"
        ),
    );
}

#[test]
fn a_single_line_if_releases_before_its_branch() {
    check(
        "If CStr(n) <= a Then c = a",
        "6c 6c ff fb fe 23 68 ff 6c 78 ff fb 4a 2f 68 ff 1c 19 00 6c 78 ff 43 70 ff 14",
    );
}

#[test]
fn two_comparisons_release_together() {
    check(
        "If (a & b = c) And (a & c = b) Then\nEnd If",
        &format!(
            "{A_AND_B} 6c 70 ff fb 30 6c 78 ff 6c 70 ff 2a 23 64 ff 6c 74 ff fb 30 c4 \
             32 04 00 68 ff 64 ff 1c 29 00 14"
        ),
    );
}

#[test]
fn every_loop_condition_releases_before_its_branch() {
    check(
        "While a & b < c\nWend",
        &format!("{A_AND_B} 6c 70 ff fb 64 2f 68 ff 1c 18 00 1e 00 00 14"),
    );
    check(
        "Do While a & b < c\nLoop",
        &format!("{A_AND_B} 6c 70 ff fb 64 2f 68 ff 1c 18 00 1e 00 00 14"),
    );
    check(
        "Do Until a & b >= c\nLoop",
        &format!("{A_AND_B} 6c 70 ff fb 64 2f 68 ff 1c 18 00 1e 00 00 14"),
    );
    check(
        "Do\nLoop Until a & b > c",
        &format!("{A_AND_B} 6c 70 ff fb 4a 2f 68 ff 1d 00 00 14"),
    );
    check(
        "Do\nLoop While F() = c",
        "0b 00 00 00 00 23 68 ff 6c 70 ff fb 30 2f 68 ff 1d 00 00 14",
    );
}

#[test]
fn a_converted_number_compared_with_a_constant_is_released() {
    check(
        "Dim i As Integer\nIf CStr(i) = \"\" Then\nEnd If",
        "6b 6a ff fb fd 23 64 ff 1b 00 00 fb 30 2f 64 ff 1c 13 00 14",
    );
}

#[test]
fn the_length_of_a_join_is_taken_from_a_temporary() {
    check("n = Len(a & b)", &format!("{A_AND_B} 4a 71 6c ff 2f 68 ff 14"));
    check("If Len(a & b) = n Then\nEnd If", &format!("{A_AND_B} 4a 6c 6c ff c7 2f 68 ff 1c 15 00 14"));
    check("If Len(a & b) Then\nEnd If", &format!("{A_AND_B} 4a fc 52 2f 68 ff 1c 13 00 14"));
    check(
        "n = Len(a & b) + Len(F())",
        &format!(
            "{A_AND_B} 4a 0b 00 00 00 00 23 64 ff 4a aa 71 6c ff 32 04 00 68 ff 64 ff 14"
        ),
    );
}

#[test]
fn a_comparison_stored_in_a_number_releases_after_the_store() {
    check("n = (a & b = c)", &format!("{A_AND_B} 6c 70 ff fb 30 e7 71 6c ff 2f 68 ff 14"));
}

#[test]
fn a_pattern_and_a_converted_number_are_kept_too() {
    check("n = (a & b) Like c", &format!("{A_AND_B} 6c 70 ff fb 7e e7 71 6c ff 2f 68 ff 14"));
    check("Dim i As Integer\nn = Len(CStr(i))", "6b 6a ff fb fd 23 64 ff 4a 71 6c ff 2f 64 ff 14");
}

/// A comparison stored in a `Variant` is made one in a temporary that the
/// variable takes over; the joined strings are released after the store.
#[test]
fn a_comparison_of_a_join_stored_in_a_variant_releases_after_the_store() {
    check(
        "Dim v As Variant\nv = (a & b = c)",
        "6c 78 ff 6c 74 ff 2a 23 58 ff 6c 70 ff fb 30 fd f8 48 ff fc f6 5c ff 2f 58 ff 14",
    );
    check(
        "Dim v As Variant\nv = a & b Like c",
        "6c 78 ff 6c 74 ff 2a 23 58 ff 6c 70 ff fb 7e fd f8 48 ff fc f6 5c ff 2f 58 ff 14",
    );
    check(
        "Dim v As Variant\nv = (a & b = c & a)",
        "6c 78 ff 6c 74 ff 2a 23 58 ff 6c 70 ff 6c 78 ff 2a 23 54 ff fb 30 fd f8 44 ff \
         fc f6 5c ff 32 04 00 58 ff 54 ff 14",
    );
}

/// Constants are joined when the statement runs, and the result is released
/// like any other join.
#[test]
fn a_join_of_constants_in_a_condition_is_made_and_released() {
    check(
        "If \"x\" & \"y\" = c Then\nEnd If",
        "1b 00 00 1b 01 00 2a 23 68 ff 6c 70 ff fb 30 2f 68 ff 1c 15 00 14",
    );
}

#[test]
fn a_condition_that_is_not_boolean_or_integer_is_converted() {
    check("If n Then\nEnd If", "6c 6c ff fc 52 1c 08 00 14");
    check("While n\nWend", "6c 6c ff fc 52 1c 0b 00 1e 00 00 14");
    check("If a Then\nEnd If", "6c 78 ff fc 57 1c 08 00 14");
    check("Dim i As Integer\nIf i Then\nEnd If", "6b 6a ff 1c 06 00 14");
    check("Dim f As Boolean\nIf f Then\nEnd If", "6b 6a ff 1c 06 00 14");
}
