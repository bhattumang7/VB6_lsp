//! `String` and `Variant` values assigned to variables and array elements: a
//! constant's, variable's or element's is copied, a computed one is moved, and
//! a computed string reaches an array element through a temporary.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

const DECLARATIONS: &str = "Dim a() As String, s As String, t As String, l As Long\n\
                            Dim v As Variant, w As Variant, q() As Variant\n";

#[track_caller]
fn check(statement: &str, expected: &str) {
    let source = format!("Sub S()\n{DECLARATIONS}{statement}\nEnd Sub\n");
    let lowered = lower(&source);
    assert!(lowered.result.is_ok(), "{statement}: {:?}", lowered.result.as_ref().err());
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(expected), "{statement}");
}

#[test]
fn a_string_element_is_copied_from_a_string_that_is_not_computed() {
    for (statement, expected) in [
        ("a(1) = s", "6c 74 ff f5 01 00 00 00 6c 78 ff 3b 14"),
        ("a(1) = \"x\"", "1b 00 00 f5 01 00 00 00 6c 78 ff 3b 14"),
        ("a(1) = a(2)", "f5 02 00 00 00 6c 78 ff 9e f5 01 00 00 00 6c 78 ff 3b 14"),
        ("a(1, 2) = s", "6c 74 ff f5 01 00 00 00 f5 02 00 00 00 6c 78 ff a7 02 00 fd 91 00 00 14"),
    ] {
        check(statement, expected);
    }
}

#[test]
fn a_computed_string_is_held_in_a_temporary_and_copied_into_the_element() {
    let from_long = "6c 6c ff fb fe 23 44 ff f5 01 00 00 00 6c 78 ff 3b 2f 44 ff 14";
    for (statement, expected) in [
        ("a(1) = l", from_long),
        ("a(1) = CStr(l)", from_long),
        ("a(1) = v", "04 5c ff fc 02 23 44 ff f5 01 00 00 00 6c 78 ff 3b 2f 44 ff 14"),
        ("a(1) = q(2)", "f5 02 00 00 00 6c 48 ff fc 96 fc 02 23 44 ff f5 01 00 00 00 6c 78 ff 3b 2f 44 ff 14"),
        ("a(1) = s & t", "6c 74 ff 6c 70 ff 2a 23 44 ff f5 01 00 00 00 6c 78 ff 3b 2f 44 ff 14"),
    ] {
        check(statement, expected);
    }
}

#[test]
fn a_variant_element_is_copied_from_what_is_not_computed() {
    for (statement, expected) in [
        ("q(1) = v", "04 5c ff f5 01 00 00 00 6c 48 ff fc b0 14"),
        ("q(1) = q(2)", "f5 02 00 00 00 6c 48 ff fc 96 f5 01 00 00 00 6c 48 ff fc b0 14"),
        ("q(1) = s", "6c 74 ff 46 38 ff f5 01 00 00 00 6c 48 ff fc b0 14"),
        ("q(1) = a(2)", "f5 02 00 00 00 6c 78 ff 9e 46 38 ff f5 01 00 00 00 6c 48 ff fc b0 14"),
        ("q(1) = \"x\"", "3a 38 ff 00 00 f5 01 00 00 00 6c 48 ff fc b0 14"),
        ("q(1, 2) = v", "04 5c ff f5 01 00 00 00 f5 02 00 00 00 6c 48 ff a7 02 00 fd 90 00 00 14"),
    ] {
        check(statement, expected);
    }
}

/// A computed value is moved into a `Variant` element. A string or the result
/// of `+` or `&` is then released.
#[test]
fn a_computed_value_is_moved_into_a_variant_element() {
    for (statement, expected) in [
        ("q(1) = 1", "28 38 ff 01 00 f5 01 00 00 00 6c 48 ff 52 14"),
        ("q(1) = l", "6c 6c ff fd 69 38 ff f5 01 00 00 00 6c 48 ff 52 14"),
        ("q(1) = v - w", "04 5c ff 04 4c ff fb 9c 38 ff f5 01 00 00 00 6c 48 ff 52 14"),
        ("q(1) = v + w", "04 5c ff 04 4c ff fb 94 38 ff f5 01 00 00 00 6c 48 ff 52 35 38 ff 14"),
        ("q(1) = s & t", "6c 74 ff 6c 70 ff 2a 46 38 ff f5 01 00 00 00 6c 48 ff 52 35 38 ff 14"),
        ("q(1, 2) = l", "6c 6c ff fd 69 38 ff f5 01 00 00 00 f5 02 00 00 00 6c 48 ff a7 02 00 fd 86 00 00 14"),
    ] {
        check(statement, expected);
    }
}

#[test]
fn a_variant_variable_is_copied_into_or_moved_into() {
    for (statement, expected) in [
        ("v = w", "04 4c ff fd 00 5c ff 14"),
        ("v = (w)", "04 4c ff fd 00 5c ff 14"),
        ("v = s", "6c 74 ff 46 38 ff fd 00 5c ff 14"),
        ("v = \"x\"", "3a 38 ff 00 00 fd 00 5c ff 14"),
        ("v = q(2)", "f5 02 00 00 00 6c 48 ff fc 96 fd 00 5c ff 14"),
        ("v = a(2)", "f5 02 00 00 00 6c 78 ff 9e 46 38 ff fd 00 5c ff 14"),
        ("v = s & t", "6c 74 ff 6c 70 ff 2a 46 38 ff fc f6 5c ff 14"),
    ] {
        check(statement, expected);
    }
}

#[test]
fn a_string_made_of_a_variant_is_moved_into_its_variable() {
    for (statement, expected) in [
        ("s = v", "04 5c ff fc 02 31 74 ff 14"),
        ("s = q(1)", "f5 01 00 00 00 6c 48 ff fc 96 fc 02 31 74 ff 14"),
        ("l = q(1)", "f5 01 00 00 00 6c 48 ff fc 96 fc 22 71 6c ff 14"),
    ] {
        check(statement, expected);
    }
}

/// A plain function's result is a `Variant`: it is converted for a `String`
/// element and moved into a `Variant`.
#[test]
fn a_plain_runtime_function_result_is_assigned_as_a_variant() {
    for (statement, expected) in [
        ("a(1) = Trim(s)", "04 74 ff 4d 38 ff 08 40 04 28 ff 0a 00 00 08 00 04 28 ff 60 23 24 ff f5 01 00 00 00 6c 78 ff 3b 2f 24 ff 35 28 ff 14"),
        ("q(1) = Trim(s)", "04 74 ff 4d 38 ff 08 40 04 28 ff 0a 00 00 08 00 04 28 ff f5 01 00 00 00 6c 48 ff 52 35 28 ff 14"),
        ("v = Trim(s)", "04 74 ff 4d 38 ff 08 40 04 28 ff 0a 00 00 08 00 04 28 ff fc f6 5c ff 14"),
    ] {
        check(statement, expected);
    }
}

#[test]
fn values_that_are_not_assigned() {
    for statement in [
        "a(1) = CStr(s)",
        "a(1) = 1",
        "a(1) = 1 + 2",
        "q(1) = Empty",
    ] {
        let source = format!("Sub S()\n{DECLARATIONS}{statement}\nEnd Sub\n");
        assert!(lower(&source).result.is_err(), "{statement}");
    }
    // Temporaries needed by both the value and an index.
    let both = "Function F(n As Long) As Long\nEnd Function\n\
                Sub S()\nDim a() As String, l As Long\na(F(1)) = l\nEnd Sub\n";
    assert_eq!(lower(both).result.err(), Some(LowerErrorKind::UnsupportedNode));
    let fixed = "Sub S()\nDim a() As String, f As String * 4\na(1) = f\nEnd Sub\n";
    assert_eq!(lower(fixed).result.err(), Some(LowerErrorKind::UnsupportedNode));
}

#[test]
fn a_variant_result_stored_into_a_string_element_is_held_as_a_string() {
    check(
        "a(1) = v & w",
        "04 5c ff 04 4c ff fb ef 38 ff 60 23 34 ff f5 01 00 00 00 6c 78 ff 3b 2f 34 ff \
         35 38 ff 14",
    );
}

#[test]
fn strings_are_released_ahead_of_variants() {
    check(
        "a(1) = v & (s & t & s)",
        "04 5c ff 6c 74 ff 6c 70 ff 2a 23 44 ff 6c 74 ff 2a 46 34 ff fb ef 24 ff 60 23 20 ff \
         f5 01 00 00 00 6c 78 ff 3b 32 04 00 44 ff 20 ff 36 04 00 34 ff 24 ff 14",
    );
}
