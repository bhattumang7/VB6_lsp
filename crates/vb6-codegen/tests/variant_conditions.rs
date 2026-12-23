//! A `Variant` condition: a comparison gives a `Boolean` directly, any other
//! value is tested for being true. What was made for it is released before the
//! branch.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

/// The code of `S`, which has the `String` `s` at -90, the `Variant`s `v` and
/// `w` at -A0 and -B0 and the array of `Variant`s `a` at -C8.
fn code(options: &str, body: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "{options}Function F() As Variant\nEnd Function\nSub S()\nDim b As Boolean\n\
         Dim n As Long\nDim s As String\nDim v As Variant\nDim w As Variant\n\
         Dim a(3) As Variant\n{body}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    match lowered.result.as_ref().err() {
        Some(error) => Err(*error),
        None => Ok(lowered.module().procs[1].code.clone()),
    }
}

#[track_caller]
fn check(body: &str, expected: &str) {
    assert_eq!(code("", body), Ok(bytes(expected)), "{body}");
}

#[test]
fn a_variable_or_element_is_tested_for_truth() {
    check("If v Then\nEnd If", "04 60 ff ff 1b 1c 08 00 14");
    check("If a(1) Then\nEnd If", "f5 01 00 00 00 04 38 ff 40 ff 1b 1c 0e 00 14");
}

#[test]
fn a_comparison_is_a_boolean_itself() {
    check("If v = w Then\nEnd If", "04 60 ff 04 50 ff fb 33 1c 0b 00 14");
    check("If v = 1 Then\nEnd If", "04 60 ff 28 24 ff 01 00 5d fb 33 1c 0e 00 14");
    check("If v > s Then\nEnd If", "04 60 ff 6c 70 ff 46 24 ff 5d fb 74 1c 0f 00 14");
}

#[test]
fn a_text_comparison_has_its_own_instruction() {
    assert_eq!(
        code("Option Compare Text\n", "If v = 1 Then\nEnd If"),
        Ok(bytes("04 60 ff 28 24 ff 01 00 5d fb 34 1c 0e 00 14"))
    );
}

#[test]
fn a_pattern_match_is_tested_for_truth() {
    check("If v Like s Then\nEnd If", "04 60 ff 6c 70 ff 46 24 ff 5d fb 7d 14 ff ff 1b 1c 13 00 14");
}

#[test]
fn a_computed_value_is_tested_and_then_released() {
    check("If v And w Then\nEnd If", "04 60 ff 04 50 ff fb 27 24 ff ff 1b 1c 0f 00 14");
    check(
        "If v + 1 Then\nEnd If",
        "04 60 ff 28 24 ff 01 00 fb 94 14 ff ff 1b 35 14 ff 1c 14 00 14",
    );
}

#[test]
fn a_comparison_releases_what_was_made_for_its_operands() {
    check(
        "If v + 1 = 2 Then\nEnd If",
        "04 60 ff 28 24 ff 01 00 fb 94 14 ff 28 04 ff 02 00 5d fb 33 35 14 ff 1c 1a 00 14",
    );
    check(
        "If v & s = s & s Then\nEnd If",
        "04 60 ff 6c 70 ff 46 24 ff fb ef 14 ff 6c 70 ff 6c 70 ff 2a 46 04 ff 5d fb 33 \
         36 04 00 14 ff 04 ff 1c 24 00 14",
    );
}

#[test]
fn until_inverts_the_truth_of_a_variant() {
    check("Do Until v\nLoop", "04 60 ff ff 1b c3 1c 0c 00 1e 00 00 14");
    check("Do\nLoop Until v = 1", "04 60 ff 28 24 ff 01 00 5d fb 33 c3 1d 00 00 14");
}

#[test]
fn a_parenthesized_variable_is_not_implemented() {
    assert_eq!(code("", "If (v) Then\nEnd If"), Err(LowerErrorKind::UnsupportedNode));
}

#[test]
fn an_object_condition_is_not_implemented() {
    assert_eq!(
        code("", "Dim o As Object\nIf o Then\nEnd If"),
        Err(LowerErrorKind::UnsupportedType)
    );
}

#[test]
fn a_function_result_is_tested_and_then_released() {
    check("If F() Then\nEnd If", "04 24 ff 0a 00 00 04 00 04 24 ff ff 1b 35 24 ff 1c 13 00 14");
}
