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
