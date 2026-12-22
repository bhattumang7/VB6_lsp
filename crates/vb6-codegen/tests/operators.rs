//! Binary operators on operands of different types: what each operand is
//! converted to, the order they are pushed in and what follows the operator.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerError;

#[track_caller]
fn check(body: &str, code: &str) {
    let lowered = lower(&format!("Sub S()\n{body}\nEnd Sub\n"));
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(code), "{body}");
}

#[track_caller]
fn refused(body: &str, error: LowerError) {
    let result = lower(&format!("Sub S()\n{body}\nEnd Sub\n")).result;
    assert_eq!(result.expect_err("refused"), error, "{body}");
}

#[test]
fn a_string_and_a_number_are_added_as_doubles() {
    check(
        "Dim s As String\nDim l As Long\nl = s + 1",
        "6c 78 ff fc 33 f4 01 eb ab e8 71 74 ff 14",
    );
}

#[test]
fn a_boolean_and_a_byte_are_added_as_integers() {
    check(
        "Dim b As Boolean\nDim y As Byte\nDim i As Integer\ni = b + y",
        "6b 7a ff fc e0 78 ff fc 14 a9 70 76 ff 14",
    );
}

#[test]
fn two_strings_added_are_concatenated() {
    check("Dim a As String, b As String\na = a + b", "6c 78 ff 6c 74 ff 2a 43 78 ff 14");
}

#[test]
fn a_date_plus_a_number_is_computed_as_a_double_and_made_a_date() {
    check("Dim d As Date\nd = d + 1", "6f 74 ff f4 01 eb ab f2 74 74 ff 14");
    // With the date on the right no conversion follows the operator.
    check("Dim d As Date\nd = 1 + d", "f4 01 eb 6f 74 ff ab 74 74 ff 14");
}

#[test]
fn two_dates_differ_by_a_double() {
    check("Dim d As Date\nDim x As Double\nx = d - d", "6f 74 ff 6f 74 ff af 74 6c ff 14");
}

#[test]
fn currency_times_a_whole_number_pushes_the_currency_first() {
    check("Dim c As Currency\nDim i As Integer\nc = i * c", "6d 74 ff 6b 72 ff b5 72 74 ff 14");
    check(
        "Dim c As Currency\nDim y As Byte\nc = c * y",
        "6d 74 ff fc e0 72 ff fc 14 b5 72 74 ff 14",
    );
}

#[test]
fn a_number_compared_with_currency_is_mirrored() {
    check(
        "Dim c As Currency\nDim i As Integer\nDim r As Boolean\nr = i < c",
        "6d 74 ff 6b 72 ff eb de 70 70 ff 14",
    );
}

#[test]
fn a_string_compared_with_a_number_compares_doubles() {
    check(
        "Dim s As String\nDim i As Integer\nDim r As Boolean\nr = s = i",
        "6c 78 ff fc 33 6b 76 ff eb c8 70 74 ff 14",
    );
}

#[test]
fn a_string_divided_whole_by_a_boolean_is_computed_in_long() {
    check(
        "Dim s As String\nDim b As Boolean\ns = s \\ b",
        "6c 78 ff 50 6b 76 ff e7 c0 fb fe 31 78 ff 14",
    );
}

#[test]
fn operators_that_need_a_temporary_or_an_object_are_refused() {
    refused("Dim a, b, c\nc = a + b", LowerError::UnsupportedNode);
    refused("Dim a, c\nc = a & \"x\"", LowerError::UnsupportedNode);
    refused("Dim a, b\nDim r As Boolean\nr = a = b", LowerError::UnsupportedNode);
    refused("Dim o As Object\nDim l As Long\nl = o + 1", LowerError::UnsupportedType);
}

#[test]
fn negations_that_convert_or_fold_are_refused() {
    refused("Dim x As Double\nx = -1.5", LowerError::UnsupportedType);
    refused("Dim s As String\ns = -s", LowerError::UnsupportedType);
    refused("Dim y As Byte\ny = -y", LowerError::UnsupportedType);
    refused("Dim x As Double\nx = Not x", LowerError::UnsupportedType);
}
