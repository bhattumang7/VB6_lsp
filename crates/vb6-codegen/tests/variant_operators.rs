//! Operators with a `Variant` result: how the operands are taken, the
//! temporaries the results are made in and which of them are released.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

#[track_caller]
fn check_source(source: &str, code: &str) {
    let lowered = lower(source);
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(code), "{source}");
}

#[track_caller]
fn check(body: &str, code: &str) {
    check_source(&format!("Sub S()\nDim v, w, x\n{body}\nEnd Sub\n"), code);
}

#[track_caller]
fn refused(body: &str, error: LowerErrorKind) {
    let source = format!("Sub S()\nDim v, w, x\n{body}\nEnd Sub\n");
    assert_eq!(lower(&source).result.expect_err("refused"), error, "{body}");
}

#[test]
fn every_operator_takes_the_addresses_of_two_variants() {
    for (operator, opcode) in [
        ("+", "94"),
        ("-", "9c"),
        ("*", "b4"),
        ("/", "bc"),
        ("\\", "ac"),
        ("Mod", "a4"),
        ("And", "27"),
        ("Or", "1f"),
        ("Xor", "17"),
        ("Eqv", "0f"),
        ("Imp", "07"),
        ("^", "ce"),
        ("Like", "7d"),
        ("=", "2f"),
        ("<>", "3c"),
        ("<=", "49"),
        (">=", "56"),
        ("<", "63"),
        (">", "70"),
    ] {
        check(
            &format!("x = v {operator} w"),
            &format!("04 6c ff 04 5c ff fb {opcode} 3c ff fc f6 4c ff 14"),
        );
    }
}

#[test]
fn a_constant_added_to_a_variant_is_an_ordinary_variant() {
    check("x = v + 1", "04 6c ff 28 3c ff 01 00 fb 94 2c ff fc f6 4c ff 14");
}

#[test]
fn a_constant_compared_with_a_variant_keeps_its_type() {
    check("x = v = 1", "04 6c ff 28 3c ff 01 00 5d fb 2f 2c ff fc f6 4c ff 14");
}

#[test]
fn a_variable_compared_with_a_variant_keeps_its_type() {
    check(
        "Dim s As String\nx = v > s",
        "04 6c ff 6c 48 ff 46 38 ff 5d fb 70 28 ff fc f6 4c ff 14",
    );
}

#[test]
fn option_compare_text_selects_the_text_comparison_and_pattern_match() {
    check_source(
        "Option Compare Text\nSub S()\nDim v, x\nx = v = \"a\"\nx = v Like \"a\"\nEnd Sub\n",
        "04 6c ff 3a 4c ff 00 00 5d fb 31 3c ff fc f6 5c ff \
         04 6c ff 3a 4c ff 00 00 5d fb 7f 3c ff fc f6 5c ff 14",
    );
}

#[test]
fn a_sum_converted_to_a_number_is_released() {
    check(
        "Dim l As Long\nl = v + w",
        "04 6c ff 04 5c ff fb 94 38 ff fc 22 71 48 ff 35 38 ff 14",
    );
}

#[test]
fn a_difference_owns_nothing_to_release() {
    check("Dim l As Long\nl = v - w", "04 6c ff 04 5c ff fb 9c 38 ff fc 22 71 48 ff 14");
    check("Dim s As String\ns = v - w", "04 6c ff 04 5c ff fb 9c 38 ff 60 31 48 ff 14");
}

#[test]
fn a_product_converted_to_a_double_and_a_comparison_converted_to_a_boolean() {
    check("Dim d As Double\nd = v * w", "04 6c ff 04 5c ff fb b4 34 ff 42 74 44 ff 14");
    check("Dim b As Boolean\nb = v = w", "04 6c ff 04 5c ff fb 2f 38 ff fc 56 70 4a ff 14");
}

#[test]
fn a_join_converted_to_a_string_gives_its_string_up() {
    check(
        "Dim s As String\ns = v & \"a\"",
        "04 6c ff 3a 38 ff 00 00 fb ef 28 ff 60 31 48 ff 35 28 ff 14",
    );
}

#[test]
fn joins_are_released_in_the_order_their_results_are_used() {
    check_source(
        "Sub S()\nDim a, b, c, d, e, s As String\ns = (a & b) & ((c & d) & e)\nEnd Sub\n",
        "04 6c ff 04 5c ff fb ef 18 ff 04 4c ff 04 3c ff fb ef 08 ff 04 2c ff fb ef f8 fe \
         fb ef e8 fe 60 31 28 ff 36 08 00 08 ff 18 ff f8 fe e8 fe 14",
    );
}

#[test]
fn the_temporaries_of_a_nested_operator_are_taken_before_those_of_conversions() {
    check_source(
        "Sub S()\nDim i As Integer, v, w, x\nx = i + (v & w)\nEnd Sub\n",
        "6b 7a ff 44 28 ff 04 68 ff 04 58 ff fb ef 38 ff fb 94 18 ff fc f6 48 ff 35 38 ff 14",
    );
}

#[test]
fn a_module_variant_is_read_and_written_in_place() {
    check_source(
        "Dim m As Variant\nSub S()\nDim x\nm = m + x\nEnd Sub\n",
        "07 08 00 00 00 04 6c ff fb 94 5c ff fd e6 08 00 00 00 14",
    );
}

#[test]
fn a_byref_variant_is_the_address_its_parameter_holds() {
    check_source(
        "Sub S(p As Variant)\nDim x\nx = p & p\nEnd Sub\n",
        "6c 0c 00 6c 0c 00 fb ef 5c ff fc f6 6c ff 14",
    );
    check_source(
        "Sub S(p As Variant)\nDim l As Long\nl = p\nEnd Sub\n",
        "6c 0c 00 fc 22 71 78 ff 14",
    );
}

#[test]
fn a_moved_result_leaves_its_temporary_to_the_next_statement() {
    check(
        "x = v + v\nx = v + v",
        "04 6c ff 04 6c ff fb 94 3c ff fc f6 4c ff 04 6c ff 04 6c ff fb 94 3c ff fc f6 4c ff 14",
    );
}

#[test]
fn operands_that_are_not_implemented_are_refused() {
    refused("x = v + Empty", LowerErrorKind::UnsupportedNode);
    refused("Dim o As Object\nx = v + o", LowerErrorKind::UnsupportedNode);
    refused("Dim i As Integer\nx = v + (i + 1)", LowerErrorKind::UnsupportedNode);
    refused("x = v + Len(\"a\")", LowerErrorKind::UnsupportedNode);
}
