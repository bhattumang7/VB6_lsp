//! Which operators on constants are computed at compile time, and how `-`,
//! `Not`, `Abs`, `Sgn`, `Int` and `Fix` convert their operand.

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
fn only_whole_number_operands_are_computed() {
    let (one_and_a_half, two_and_a_half) =
        ("fa 00 00 00 00 00 00 f8 3f", "fa 00 00 00 00 00 00 04 40");
    check(
        "Dim x As Double\nx = 1.5 + 2.5",
        &format!("{one_and_a_half} {two_and_a_half} ab 74 74 ff 14"),
    );
    check(
        "Dim b As Boolean\nb = 1.5 = 2.5",
        &format!("{one_and_a_half} {two_and_a_half} c8 70 7a ff 14"),
    );
}

#[test]
fn a_negated_floating_or_currency_constant_is_negated_when_the_code_runs() {
    check("Dim x As Double\nx = -1.5", "fa 00 00 00 00 00 00 f8 3f b9 74 74 ff 14");
    check("Dim c As Currency\nc = -1@", "f6 10 27 00 00 00 00 00 00 ba 72 74 ff 14");
}

#[test]
fn a_negated_whole_number_constant_is_computed_if_it_fits() {
    check("Dim i As Integer\ni = -True", "f4 01 70 7a ff 14");
    check("Dim l As Long\nl = -32768", "f5 00 80 ff ff 71 78 ff 14");
    check("Dim l As Long\nl = -(-32768)", "f5 00 80 00 00 71 78 ff 14");
    check("Dim i As Integer\ni = -(&H8000)", "f3 00 80 b7 70 7a ff 14");
}

#[test]
fn not_on_a_constant() {
    check("Dim b As Boolean\nb = Not True", "f4 00 70 7a ff 14");
    check("Dim l As Long\nl = Not 100000", "f5 5f 79 fe ff 71 78 ff 14");
    // The complement of a `Byte` does not fit one.
    check("Dim y As Byte\nConst k As Byte = 5\ny = Not k", "f4 05 fb be fc f0 7a ff 14");
}

#[test]
fn a_byte_constant_is_converted_when_the_code_runs() {
    let five = "Dim i As Integer\nConst k As Byte = 5";
    check(&format!("{five}\ni = -k"), "f4 05 fc 14 b7 70 7a ff 14");
    check(&format!("{five}\ni = k + 1"), "f4 05 fc 14 f4 01 a9 70 7a ff 14");
}

#[test]
fn an_operand_of_negate_is_converted_to_the_type_computed_in() {
    check("Dim x As Single\nx = -x", "6e 78 ff b9 73 78 ff 14");
    check("Dim y As Byte\ny = -y", "fc e0 7a ff fc 14 b7 fc 0d fc f0 7a ff 14");
    check("Dim b As Boolean\nDim i As Integer\ni = -b", "6b 7a ff b7 70 78 ff 14");
    check("Dim s As String\ns = -s", "6c 78 ff fc 33 b9 fc 00 31 78 ff 14");
    check("Dim d As Date\nd = -d", "6f 74 ff b9 74 74 ff 14");
    check("Dim x As Double\nx = Not x", "6f 74 ff e8 c3 ec 74 74 ff 14");
}

#[test]
fn abs_sgn_and_int_of_whole_number_constants_are_computed() {
    check("Dim i As Integer\ni = Abs(-5) + Sgn(-100000) + Int(7)", "f4 0b 70 7a ff 14");
    check("Dim i As Integer\ni = Abs(&H8000)", "f3 00 80 bb 70 7a ff 14");
}

#[test]
fn intrinsics_that_leave_or_convert_their_operand() {
    check("Dim y As Byte\ny = Abs(y)", "fc e0 7a ff fc f0 7a ff 14");
    check("Dim y As Byte\ny = Int(y)", "fc e0 7a ff fc f0 7a ff 14");
    check("Dim y As Byte\nDim i As Integer\ni = Sgn(y)", "fc e0 7a ff fc 14 fb f3 70 78 ff 14");
    check("Dim s As String\nDim x As Double\nx = Int(s)", "6c 78 ff fc 33 fb e7 74 70 ff 14");
    check("Dim d As Date\nd = Fix(d)", "6f 74 ff fb df 74 74 ff 14");
}

#[test]
fn a_constant_has_its_declared_type() {
    check("Dim x As Double\nConst k As Double = 5\nx = k", "fa 00 00 00 00 00 00 14 40 74 74 ff 14");
    check("Dim c As Currency\nConst k As Currency = 5\nc = k", "f6 50 c3 00 00 00 00 00 00 72 74 ff 14");
    check("Dim b As Boolean\nConst k As Boolean = 5\nb = k", "f4 ff 70 7a ff 14");
    check("Dim x As Single\nConst k As Single = 1.5\nx = k", "f9 00 00 c0 3f 73 78 ff 14");
}

#[test]
fn a_single_literal_keeps_its_value() {
    check("Dim x As Single\nx = 1.5!", "f9 00 00 c0 3f 73 78 ff 14");
}

#[test]
fn a_constant_without_a_type_has_the_type_of_its_value() {
    check("Dim i As Integer\nConst k = 5\ni = k + 1", "f4 06 70 7a ff 14");
    check("Dim l As Long\nConst k = -100000\nl = k", "f5 60 79 fe ff 71 78 ff 14");
}

#[test]
fn what_cannot_be_computed_or_converted_is_refused() {
    let smallest = "Dim l As Long\nl = &H80000000 Mod &HFFFFFFFF";
    refused(smallest, LowerErrorKind::UnsupportedNode);
    refused("Dim o As Object\nDim l As Long\nl = -o", LowerErrorKind::UnsupportedType);
    refused("Dim o As Object\nDim l As Long\nl = Abs(o)", LowerErrorKind::UnsupportedNode);
}

#[test]
fn a_conversion_function_changes_the_type_of_some_constants_in_place() {
    check("Dim l As Long\nl = CLng(5)", "f5 05 00 00 00 71 78 ff 14");
    check("Dim l As Long\nl = CLng((-5))", "f5 fb ff ff ff 71 78 ff 14");
    check("Dim i As Integer\ni = CInt(5)", "f4 05 70 7a ff 14");
    check("Dim i As Integer\ni = CInt(True)", "f4 ff 70 7a ff 14");
    // The result is a constant still, which the assignment widens in place.
    check("Dim l As Long\nl = CInt(5)", "f5 05 00 00 00 71 78 ff 14");
    check("Dim y As Byte\ny = CByte(True)", "f3 ff 00 fc f0 7a ff 14");
}

#[test]
fn a_conversion_function_converts_other_constants_when_the_code_runs() {
    check("Dim i As Integer\ni = CInt(100000)", "f5 a0 86 01 00 e4 70 7a ff 14");
}

#[test]
fn a_constant_given_by_an_expression_is_its_value() {
    check("Const k = 1 + 2\nDim i As Integer\ni = k", "f4 03 70 7a ff 14");
    check("Const a = 100\nConst k = a * 2 + 1\nDim i As Integer\ni = k", "f3 c9 00 70 7a ff 14");
    check("Const k As Long = 2.5\nDim l As Long\nl = k", "f5 02 00 00 00 71 78 ff 14");
    check("Const k = 10 / 4\nDim x As Double\nx = k", "fa 00 00 00 00 00 00 04 40 74 74 ff 14");
    check("Const k = 1 < 2\nDim b As Boolean\nb = k", "f4 ff 70 7a ff 14");
}

#[test]
fn a_constant_whose_text_depends_on_the_locale_is_refused() {
    refused("Const k = \"a\" & 1.5\nDim s As String\ns = k", LowerErrorKind::UnsupportedType);
    refused("Const k = \"2\" * 3\nDim i As Integer\ni = k", LowerErrorKind::UnsupportedType);
}

#[test]
fn a_typed_constant_is_converted_to_its_type() {
    // Halves round to even.
    check("Dim i As Integer\nConst k As Integer = 1.5\ni = k", "f4 02 70 7a ff 14");
    let code = |body: &str| lower(&format!("Sub S()\n{body}\nEnd Sub\n")).module().procs[0].code.to_vec();
    assert_eq!(code("Dim s As String\nConst k As String = 5\ns = k"), code("Dim s As String\ns = \"5\""));
    assert_eq!(code("Dim s As String\nConst k = \"a\" & 1 & \"b\"\ns = k"), code("Dim s As String\ns = \"a1b\""));
}
