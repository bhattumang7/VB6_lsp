//! A value of one type stored in, or passed to, a place of another.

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
fn a_floating_constant_is_converted_when_the_code_runs() {
    let one_and_a_half = "fa 00 00 00 00 00 00 f8 3f";
    check("Dim l As Long\nl = 1.5", &format!("{one_and_a_half} e8 71 78 ff 14"));
    check("Dim c As Currency\nc = 1.5", &format!("{one_and_a_half} f1 72 74 ff 14"));
    check("Dim x As Single\nx = 1.5", &format!("{one_and_a_half} 73 78 ff 14"));
    check("Dim d As Date\nd = 1.5", &format!("{one_and_a_half} f2 74 74 ff 14"));
}

#[test]
fn a_whole_number_constant_is_narrowed_when_the_code_runs() {
    check("Dim b As Byte\nb = 5", "f4 05 fc 0d fc f0 7a ff 14");
    check("Dim b As Byte\nb = 300", "f3 2c 01 fc 0d fc f0 7a ff 14");
    check("Dim i As Integer\ni = 100000", "f5 a0 86 01 00 e4 70 7a ff 14");
}

#[test]
fn an_integer_constant_becomes_a_long_or_boolean_constant() {
    check("Dim l As Long\nl = 5", "f5 05 00 00 00 71 78 ff 14");
    check("Dim b As Boolean\nb = 5", "f4 ff 70 7a ff 14");
}

#[test]
fn a_string_constant_is_converted() {
    check("Dim l As Long\nl = \"5\"", "1b 00 00 50 71 78 ff 14");
}

#[test]
fn a_boolean_converts_in_its_own_way() {
    // to Boolean
    check("Dim b As Boolean\nDim i As Integer\nb = i", "6b 78 ff fc 51 70 7a ff 14");
    // from Boolean: nothing for Integer and Byte
    check("Dim b As Boolean\nDim i As Integer\ni = b", "6b 7a ff 70 78 ff 14");
    check("Dim b As Boolean\nDim y As Byte\ny = b", "6b 7a ff fc f0 78 ff 14");
    check("Dim b As Boolean\nDim l As Long\nl = b", "6b 7a ff e7 71 74 ff 14");
    check("Dim b As Boolean\nDim s As String\ns = b", "6b 7a ff fe c7 31 74 ff 14");
    check(
        "Dim s As String\nDim b As Boolean\ns = b & \"x\"",
        "6b 76 ff fe c7 23 70 ff 1b 00 00 2a 31 78 ff 2f 70 ff 14",
    );
}

#[test]
fn a_variant_converts_to_boolean() {
    check("Dim v\nDim b As Boolean\nb = v", "04 6c ff fc 56 70 6a ff 14");
}

#[test]
fn a_date_is_made_by_way_of_a_floating_value() {
    check("Dim d As Date\nd = 1", "f4 01 eb f2 74 74 ff 14");
    check("Dim d As Date\nDim s As String\nd = s", "6c 70 ff fe c9 74 74 ff 14");
}

#[test]
fn a_date_converts_to_other_types() {
    check("Dim d As Date\nDim x As Double\nx = d", "6f 74 ff 74 6c ff 14");
    check("Dim d As Date\nDim s As String\ns = d", "6f 74 ff fe c8 31 70 ff 14");
    check("Dim d As Date\nDim y As Byte\ny = d", "6f 74 ff e5 fc f0 72 ff 14");
}

#[test]
fn a_date_constant_is_pushed_as_it_is() {
    let serial = "fa 00 00 00 00 00 00 08 40";
    check("Dim d As Date\nd = #1/2/1900#", &format!("{serial} 74 74 ff 14"));
    check("Dim x As Double\nx = #1/2/1900#", &format!("{serial} 74 74 ff 14"));
}

#[test]
fn operators_on_whole_number_constants_are_computed_at_compile_time() {
    check("Dim i As Integer\ni = 1 + 2", "f4 03 70 7a ff 14");
    check("Dim i As Integer\ni = (6 And 3) * -2", "f4 fc 70 7a ff 14");
    check("Dim l As Long\nl = 100000 Mod 7", "f5 05 00 00 00 71 78 ff 14");
    check("Dim b As Boolean\nb = 1 < 2", "f4 ff 70 7a ff 14");
}

#[test]
fn an_operator_that_cannot_be_computed_is_left_to_run() {
    check("Dim i As Integer\ni = 30000 + 30000", "f3 30 75 f3 30 75 a9 70 7a ff 14");
    check("Dim i As Integer\ni = 7 \\ 0", "f4 07 f4 00 bf 70 7a ff 14");
}

#[test]
fn both_sides_of_a_concatenation_become_strings() {
    check(
        "Dim s As String\ns = \"a\" & 1.5",
        "1b 00 00 fa 00 00 00 00 00 00 f8 3f fc 00 23 74 ff 2a 31 78 ff 2f 74 ff 14",
    );
}

#[test]
fn a_case_value_is_converted_to_the_subjects_type() {
    check(
        "Dim l As Long\nSelect Case l\nCase 1.5\nEnd Select",
        "6c 78 ff 71 74 ff 6c 74 ff fa 00 00 00 00 00 00 f8 3f e8 c7 1c 17 00 14",
    );
}

#[test]
fn an_array_index_is_converted_to_long() {
    check(
        "Dim a(2) As Long\nDim i As Integer\na(i) = 1",
        "f5 01 00 00 00 6b 5e ff e7 04 64 ff a3 14",
    );
}

#[test]
fn conversions_that_are_not_implemented_are_refused() {
    refused("Dim s As String\nDim l As Long\nl = s + 1", LowerError::UnsupportedType);
    refused("Dim o As Object\nDim l As Long\nl = o", LowerError::UnsupportedType);
    refused("Dim v\nv = v + 1.5", LowerError::UnsupportedNode);
    refused("Dim b As Boolean\nDim s As String\ns = CStr(b)", LowerError::UnsupportedNode);
}
