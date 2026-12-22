//! A value of one type stored in, or passed to, a place of another.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

#[track_caller]
fn check(body: &str, code: &str) {
    let lowered = lower(&format!("Sub S()\n{body}\nEnd Sub\n"));
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(code), "{body}");
}

#[track_caller]
fn refused(body: &str, error: LowerErrorKind) {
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
    refused("Dim o As Object\nDim l As Long\nl = o", LowerErrorKind::UnsupportedType);
}

#[test]
fn cbool_converts_from_each_type_that_is_not_already_boolean() {
    check("Dim b As Boolean\nDim i As Integer\nb = CBool(i)", "6b 78 ff fc 51 70 7a ff 14");
    check("Dim b As Boolean\nDim x As Double\nb = CBool(x)", "6f 70 ff fc 54 70 7a ff 14");
    check("Dim s As String\nDim b As Boolean\nb = CBool(s)", "6c 78 ff fc 57 70 76 ff 14");
    check("Dim b As Boolean\nDim c As Boolean\nc = CBool(b)", "6b 7a ff 70 78 ff 14");
    check("Dim b As Boolean\nb = CBool(5)", "f4 ff 70 7a ff 14");
}

#[test]
fn cdate_takes_a_floating_value_through_double() {
    // A `Double` and a `Single` have an instruction of their own before the date is made.
    check("Dim d As Date\nDim x As Double\nd = CDate(x)", "6f 6c ff fc 3b f2 74 74 ff 14");
    check("Dim d As Date\nDim x As Single\nd = CDate(x)", "6e 70 ff fc 3a f2 74 74 ff 14");
    check("Dim d As Date\nDim c As Currency\nd = CDate(c)", "6d 6c ff fc 39 f2 74 74 ff 14");
    check("Dim d As Date\nDim i As Integer\nd = CDate(i)", "6b 72 ff eb f2 74 74 ff 14");
    check("Dim d As Date\nDim s As String\nd = CDate(s)", "6c 70 ff fe c9 74 74 ff 14");
    check("Dim d As Date\nd = CDate(d)", "6f 74 ff 74 74 ff 14");
}

#[test]
fn csng_has_instructions_of_its_own() {
    let single = |source: &str, code: &str| {
        check(&format!("Dim x As Single\nDim v As {source}\nx = CSng(v)"), code);
    };
    single("Integer", "6b 76 ff eb 73 78 ff 14");
    single("Boolean", "6b 76 ff eb 73 78 ff 14");
    single("Long", "6c 74 ff fc 3e 73 78 ff 14");
    single("Double", "6f 70 ff fc 40 73 78 ff 14");
    single("Date", "6f 70 ff fc 40 73 78 ff 14");
    single("String", "6c 74 ff fc 43 73 78 ff 14");
}

#[test]
fn csng_rounds_a_computed_single_only() {
    check("Dim x As Single\nx = CSng(x)", "6e 78 ff 73 78 ff 14");
    check("Dim x As Single\nx = CSng(x + x)", "6e 78 ff 6e 78 ff ab ea 73 78 ff 14");
    check("Dim x As Single\nx = CSng((x * 2!))", "6e 78 ff f9 00 00 00 40 b3 ea 73 78 ff 14");
    // Rounded once, however many times it is asked for.
    check("Dim x As Single\nx = CSng(CSng(x + x))", "6e 78 ff 6e 78 ff ab ea 73 78 ff 14");
    // An element is held as it is, like a variable.
    check("Dim x As Single\nDim a(1) As Single\nx = CSng(a(0))", "f5 00 00 00 00 04 60 ff a0 73 78 ff 14");
}

#[test]
fn cdbl_converts_even_a_double() {
    check("Dim d As Double\nd = CDbl(d)", "6f 74 ff fc 3b 74 74 ff 14");
    check("Dim d As Double\nd = CDbl(1.5)", "fa 00 00 00 00 00 00 f8 3f fc 3b 74 74 ff 14");
    check("Dim x As Single\nDim d As Double\nd = CDbl(x)", "6e 78 ff fc 3a 74 70 ff 14");
    check("Dim d As Double\nDim c As Currency\nd = CDbl(c)", "6d 6c ff fc 39 74 74 ff 14");
    check("Dim d As Double\nDim i As Integer\nd = CDbl(i)", "6b 72 ff eb 74 74 ff 14");
    check("Dim d As Double\nDim t As Date\nd = CDbl(t)", "6f 6c ff ed 74 74 ff 14");
}

#[test]
fn cbyte_of_a_boolean_converts() {
    check("Dim y As Byte\nDim b As Boolean\ny = CByte(b)", "6b 78 ff fc 38 fc f0 7a ff 14");
    check("Dim y As Byte\nDim l As Long\ny = CByte(l)", "6c 74 ff fc 0e fc f0 7a ff 14");
}

#[test]
fn cstr_of_a_string_is_the_string() {
    check("Dim s As String\ns = CStr(s)", "6c 78 ff 43 78 ff 14");
}

#[test]
fn cstr_hands_its_new_string_to_a_string_variable() {
    check("Dim b As Boolean\nDim s As String\ns = CStr(b)", "6b 7a ff fe c7 31 74 ff 14");
    check("Dim d As Date\nDim s As String\ns = CStr(d)", "6f 74 ff fe c8 31 70 ff 14");
    check("Dim i As Integer\nDim s As String\ns = (CStr(i))", "6b 7a ff fb fd 31 74 ff 14");
}

#[test]
fn a_new_string_from_cstr_used_any_other_way_is_refused() {
    for body in [
        "l = CStr(i)",
        "l = CLng(CStr(i))",
        "l = Len(CStr(i))",
        "s = CStr(i) & \"1\"",
        "If CStr(i) = \"\" Then\nEnd If",
    ] {
        let body = format!("Dim i As Integer\nDim l As Long\nDim s As String\n{body}");
        refused(&body, LowerErrorKind::UnsupportedNode);
    }
}

#[test]
fn a_byte_is_made_from_a_date_by_way_of_integer() {
    check("Dim y As Byte\nDim d As Date\ny = d", "6f 70 ff e5 fc f0 7a ff 14");
    check("Dim y As Byte\nDim d As Date\ny = CByte(d)", "6f 70 ff e5 fc 0d fc f0 7a ff 14");
}

#[test]
fn csng_rounds_a_negated_single() {
    check("Dim x As Single\nx = CSng(-x)", "6e 78 ff b9 ea 73 78 ff 14");
}
