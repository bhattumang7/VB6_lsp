//! Where a floating-point value is left decides how it is stored or pushed.

mod common;

use common::{bytes, lower};

#[track_caller]
fn check(body: &str, code: &str) {
    let lowered = lower(&format!("Sub S()\n{body}\nEnd Sub\n"));
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(code), "{body}");
}

#[test]
fn an_operand_stays_on_the_floating_point_stack() {
    check("Dim x As Double\nDim y As Double\nx = y", "6f 6c ff 74 74 ff 14");
    check("Dim x As Single\nDim y As Single\nx = y", "6e 74 ff 73 78 ff 14");
}

#[test]
fn a_computed_value_is_stored_from_the_floating_point_stack() {
    check("Dim x As Double\nDim y As Double\nx = -y", "6f 6c ff b9 74 74 ff 14");
}

#[test]
fn a_constant_element_and_case_value_are_loaded_on_the_floating_point_stack() {
    check("Dim a(2) As Double\na(1) = 1.5", "fa 00 00 00 00 00 00 f8 3f f5 01 00 00 00 04 64 ff a6 14");
    check(
        "Dim x As Double\nSelect Case x\nCase 1.5\nEnd Select",
        "6f 74 ff 74 6c ff 6f 6c ff fa 00 00 00 00 00 00 f8 3f c8 1c 16 00 14",
    );
}

#[test]
fn a_pushed_value_leaves_the_floating_point_stack() {
    // A variable is pushed as it is stored; a constant has a pushing form.
    check("Dim d As Double\nPrint #1, d", "6d 74 ff f4 01 ff 0e 00 00 10 00 14");
    check("Print #1, #1/2/1900#", "f6 00 00 00 00 00 00 08 40 f4 01 ff 0e 00 00 10 00 14");
    // A computed value is moved off the floating-point stack.
    check(
        "Dim x As Double\nDim y As Double\nPrint #1, x + y",
        "6f 74 ff 6f 6c ff ab 39 f4 01 ff 0e 00 00 10 00 14",
    );
}

#[test]
fn parameters_and_module_variables_are_pushed_as_they_are_stored() {
    let lowered = lower("Dim m As Double\nSub S(p As Double)\nPrint #1, p; m\nEnd Sub\n");
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes("95 08 00 00 00 81 0c 00 f4 01 ff 0e 00 00 18 00 14"));
}

#[test]
fn a_print_item_is_pushed_as_computed_with_no_conversion() {
    check(
        "Dim x As Double\nDim y As Double\nPrint #1, x + y",
        "6f 74 ff 6f 6c ff ab 39 f4 01 ff 0e 00 00 10 00 14",
    );
    check(
        "Dim x As Single\nPrint #1, x; -x",
        "6e 78 ff b9 37 6c 78 ff f4 01 ff 0e 00 00 10 00 14",
    );
}

#[test]
fn a_comparison_rounds_a_computed_operand_to_the_first_operand_type() {
    let single = "Dim a As Single\nDim b As Single\nDim r As Boolean\n";
    check(&format!("{single}r = a < b"), "6e 78 ff 6e 74 ff d2 70 72 ff 14");
    check(&format!("{single}r = a + b < b"), "6e 78 ff 6e 74 ff ab ea 6e 74 ff d2 70 72 ff 14");
    check(&format!("{single}r = -a = b"), "6e 78 ff b9 ea 6e 74 ff c8 70 72 ff 14");
    check(&format!("{single}r = Abs(a) > b"), "6e 78 ff bd ea 6e 74 ff dc 70 72 ff 14");
    check(
        "Dim a As Double\nDim b As Double\nDim r As Boolean\nr = a < b * b",
        "6f 74 ff 6f 6c ff 6f 6c ff b3 ed d2 70 6a ff 14",
    );
}

#[test]
fn a_comparison_converts_the_other_floating_type() {
    check(
        "Dim a As Single\nDim b As Double\nDim r As Boolean\nr = a < b",
        "6e 78 ff 6f 70 ff ea d2 70 6e ff 14",
    );
    check("Dim b As Double\nDim r As Boolean\nr = b > 1!", "6f 74 ff ea f9 00 00 80 3f dc 70 72 ff 14");
}

#[test]
fn a_number_compared_with_a_date_is_converted_when_it_comes_first() {
    let dim = "Dim a As Double\nDim d As Date\nDim r As Boolean\n";
    check(&format!("{dim}r = a > d"), "6f 74 ff ed 6f 6c ff dc 70 6a ff 14");
    check(&format!("{dim}r = d > a"), "6f 6c ff 6f 74 ff dc 70 6a ff 14");
    check(&format!("{dim}r = a > -d"), "6f 74 ff ed 6f 6c ff b9 ed dc 70 6a ff 14");
    check(
        "Dim a As Single\nDim d As Date\nDim r As Boolean\nr = a > d",
        "6e 78 ff ed 6f 70 ff dc 70 6e ff 14",
    );
}

#[test]
fn a_case_value_is_brought_to_the_precision_of_the_subject() {
    check(
        "Dim x As Double\nSelect Case x\nCase x + x\nEnd Select",
        "6f 74 ff 74 6c ff 6f 6c ff 6f 74 ff 6f 74 ff ab ed c8 1c 15 00 14",
    );
    check(
        "Dim x As Single\nDim y As Double\nSelect Case x\nCase y\nEnd Select",
        "6e 78 ff 73 6c ff 6e 6c ff 6f 70 ff ea c8 1c 11 00 14",
    );
    let dim = "Dim x As Double\nDim d As Date\nSelect Case x\n";
    check(&format!("{dim}Case d\nEnd Select"), "6f 74 ff 74 64 ff 6f 64 ff 6f 6c ff c8 1c 10 00 14");
    check(&format!("{dim}Case -d\nEnd Select"), "6f 74 ff 74 64 ff 6f 64 ff 6f 6c ff b9 ed c8 1c 12 00 14");
}

#[test]
fn the_result_of_a_function_is_a_computed_value() {
    let lowered = lower(
        "Function F() As Single\nEnd Function\nSub S()\nDim s As Single\ns = CSng(F())\nDim r As Boolean\nr = F() = s\nEnd Sub\n",
    );
    assert_eq!(
        lowered.module().procs[1].code.to_vec(),
        bytes("0a 00 00 00 00 ea 73 78 ff 0a 00 00 00 00 ea 6e 78 ff c8 70 76 ff 14")
    );
}

#[test]
fn a_library_function_result_is_brought_to_the_precision_of_the_comparison() {
    let declarations = "Dim s As String, d As Double, f As Single, b As Boolean";
    for (body, code) in [
        ("b = Val(s) > d", "6c 78 ff 0a 00 00 04 00 ed 6f 70 ff dc 70 6a ff 14"),
        ("b = d > Val(s)", "6f 70 ff 6c 78 ff 0a 00 00 04 00 ed dc 70 6a ff 14"),
        ("b = f > Val(s)", "6e 6c ff 6c 78 ff 0a 00 00 04 00 ea dc 70 6a ff 14"),
        ("b = Val(s) > f", "6c 78 ff 0a 00 00 04 00 ea 6e 6c ff dc 70 6a ff 14"),
        ("f = CSng(Val(s))", "6c 78 ff 0a 00 00 04 00 fc 40 73 6c ff 14"),
    ] {
        check(&format!("{declarations}\n{body}"), code);
    }
}
