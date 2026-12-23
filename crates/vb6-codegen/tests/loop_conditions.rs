//! `Until` tests the opposite of its condition and branches as `While` does.

mod common;

use common::{bytes, lower};

/// The code of `S`, which has the `Boolean` `b` at -86, the `Integer` `i` at
/// -88, the `Long` `n` at -8C, the `String`s `s` and `x` at -90 and -94, the
/// `Object` `o` at -98, the `Byte` `y` at -9A and the `Double` `d` at -A4.
#[track_caller]
fn check(body: &str, expected: &str) {
    let source = format!(
        "Sub S()\nDim b As Boolean\nDim i As Integer\nDim n As Long\nDim s As String\n\
         Dim x As String\nDim o As Object\nDim y As Byte\nDim d As Double\n{body}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    let code = lowered.result.as_ref().map(|module| module.procs[0].code.clone());
    assert_eq!(code.map_err(|error| *error), Ok(bytes(expected)), "{body}");
}

/// Check `Do Until condition` and `Loop Until condition` around no statements,
/// where `value` is the code testing the opposite of the condition and `end` is
/// where the code after the first loop starts.
#[track_caller]
fn until(condition: &str, value: &str, end: &str) {
    check(&format!("Do Until {condition}\nLoop"), &format!("{value} 1c {end} 1e 00 00 14"));
    check(&format!("Do\nLoop Until {condition}"), &format!("{value} 1d 00 00 14"));
}

#[test]
fn a_boolean_is_inverted() {
    until("b", "6b 7a ff c3", "0a 00");
    check("Do While Not b\nLoop", "6b 7a ff c3 1c 0a 00 1e 00 00 14");
    until("o Is Nothing", "6c 68 ff fc 63 fb d2 c3", "0e 00");
    until("x Like s", "6c 6c ff 6c 70 ff fb 7e c3", "0f 00");
}

#[test]
fn an_integer_is_compared_with_zero() {
    until("i", "6b 78 ff f4 00 c6", "0c 00");
    until("(i)", "6b 78 ff f4 00 c6", "0c 00");
    until("5", "f4 05 f4 00 c6", "0b 00");
}

#[test]
fn any_other_value_is_made_boolean_and_inverted() {
    until("n", "6c 74 ff fc 52 c3", "0c 00");
    until("y", "fc e0 66 ff fc 50 c3", "0d 00");
    until("d", "6f 5c ff fc 54 c3", "0c 00");
    until("1.5", "fa 00 00 00 00 00 00 f8 3f fc 54 c3", "12 00");
}

#[test]
fn a_comparison_is_made_the_other_way() {
    until("i > 1", "6b 78 ff f4 01 d5", "0c 00");
    until("(i > 1)", "6b 78 ff f4 01 d5", "0c 00");
}

#[test]
fn a_constant_comparison_is_computed_and_then_inverted() {
    until("1 = 1", "f4 ff c3", "09 00");
    until("True", "f4 ff c3", "09 00");
}

#[test]
fn strings_made_for_the_condition_are_released_after_it_is_inverted() {
    check(
        "Do Until s & s = s\nLoop",
        "6c 70 ff 6c 70 ff 2a 23 58 ff 6c 70 ff fb 3d 2f 58 ff 1c 18 00 1e 00 00 14",
    );
    check(
        "Do Until Len(s & s)\nLoop",
        "6c 70 ff 6c 70 ff 2a 23 58 ff 4a fc 52 c3 2f 58 ff 1c 17 00 1e 00 00 14",
    );
}

#[test]
fn an_until_while_loop_body_is_passed_over_when_it_ends() {
    check("Do Until b\ni = 1\nLoop", "6b 7a ff c3 1c 0f 00 f4 01 70 78 ff 1e 00 00 14");
    check("Do\ni = 1\nLoop Until b", "f4 01 70 78 ff 6b 7a ff c3 1d 00 00 14");
}
