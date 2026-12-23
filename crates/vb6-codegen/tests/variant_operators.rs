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
    refused("Dim o As Object\nx = v + o", LowerErrorKind::UnsupportedNode);
    // `Len` of a constant is not implemented.
    refused("x = v + Len(\"a\")", LowerErrorKind::UnsupportedNode);
}

#[test]
fn a_whole_constant_computed_now_is_one_constant() {
    for (body, code) in [
        ("x = v + -1", "04 6c ff 28 3c ff ff ff fb 94 2c ff fc f6 4c ff 14"),
        ("x = v + (1 + 2)", "04 6c ff 28 3c ff 03 00 fb 94 2c ff fc f6 4c ff 14"),
        ("x = v = (1 + 2)", "04 6c ff 28 3c ff 03 00 5d fb 2f 2c ff fc f6 4c ff 14"),
        ("x = v & (1 = 2)", "04 6c ff fc 66 3c ff fb ef 2c ff fc f6 4c ff 14"),
    ] {
        check(body, code);
    }
}

#[test]
fn a_floating_constant_part_is_computed_at_run_time() {
    check(
        "Dim i As Integer\nx = v + (i + (1.5 + 2.5))",
        "04 6c ff 6b 4a ff eb fa 00 00 00 00 00 00 f8 3f fa 00 00 00 00 00 00 04 40 ab ab fd 6b \
         38 ff fb 94 28 ff fc f6 4c ff 14",
    );
}

#[test]
fn a_computed_number_is_converted_where_it_stands() {
    check(
        "Dim i As Integer\nx = v + (i + 1)",
        "04 6c ff 6b 4a ff f4 01 a9 44 38 ff fb 94 28 ff fc f6 4c ff 14",
    );
    check(
        "Dim i As Integer\nx = v = i + 1",
        "04 6c ff 6b 4a ff f4 01 a9 44 38 ff 5d fb 2f 28 ff fc f6 4c ff 14",
    );
    check(
        "Dim i As Integer\nx = -i * v",
        "6b 4a ff b7 44 38 ff 04 6c ff fb b4 28 ff fc f6 4c ff 14",
    );
    check(
        "Dim d As Double\nx = (d * d) + v",
        "6f 44 ff 6f 44 ff b3 fd 6b 34 ff 04 6c ff fb 94 24 ff fc f6 4c ff 14",
    );
    check(
        "Dim i As Long, d As Single\nx = (i + d) * d + v",
        "6c 48 ff ec 6e 44 ff ab 6e 44 ff b3 fd 6b 34 ff 04 6c ff fb 94 24 ff fc f6 4c ff 14",
    );
}

#[test]
fn a_variant_made_of_a_joined_string_owns_it() {
    check(
        "Dim s As String, t As String\nx = v + (s & t)",
        "04 6c ff 6c 48 ff 6c 44 ff 2a 46 34 ff fb 94 24 ff fc f6 4c ff 35 34 ff 14",
    );
    check(
        "Dim s As String, t As String\nx = v = s & t",
        "04 6c ff 6c 48 ff 6c 44 ff 2a 46 34 ff 5d fb 2f 24 ff fc f6 4c ff 35 34 ff 14",
    );
    check(
        "Dim s As String\nx = v & (\"a\" & s)",
        "04 6c ff 1b 00 00 6c 48 ff 2a 46 38 ff fb ef 28 ff fc f6 4c ff 35 38 ff 14",
    );
}

#[test]
fn a_by_reference_variant_takes_a_moved_result() {
    for (body, code) in [
        ("p = v + w", "04 6c ff 04 5c ff fb 94 3c ff 62 0c 00 14"),
        ("p = p + v", "6c 0c 00 04 6c ff fb 94 3c ff 62 0c 00 14"),
        ("p = 5", "28 3c ff 05 00 62 0c 00 14"),
    ] {
        check_source(&format!("Sub S(p As Variant)\nDim v, w, x\n{body}\nEnd Sub\n"), code);
    }
}

#[test]
fn empty_and_null_are_variants_with_temporaries_taken_where_they_are_written() {
    for (body, code) in [
        ("x = v + Empty", "04 6c ff fc 67 3c ff fb 94 2c ff fc f6 4c ff 14"),
        ("x = Empty & v", "fc 67 3c ff 04 6c ff fb ef 2c ff fc f6 4c ff 14"),
        ("x = v = Null", "04 6c ff fc 64 3c ff fb 2f 2c ff fc f6 4c ff 14"),
        (
            "x = Null + (v + w)",
            "fc 64 3c ff 04 6c ff 04 5c ff fb 94 2c ff fb 94 1c ff fc f6 4c ff 35 2c ff 14",
        ),
        (
            "x = (v + w) + Null",
            "04 6c ff 04 5c ff fb 94 3c ff fc 64 2c ff fb 94 1c ff fc f6 4c ff 35 3c ff 14",
        ),
    ] {
        check(body, code);
    }
}

#[test]
fn two_constants_with_a_variant_result_are_operated_on_at_run_time() {
    for (body, code) in [
        ("x = Null + Empty", "fc 64 3c ff fc 67 2c ff fb 94 1c ff fc f6 4c ff 14"),
        ("x = Empty + 1", "fc 67 3c ff 28 2c ff 01 00 fb 94 1c ff fc f6 4c ff 14"),
        ("x = Null & \"a\"", "fc 64 3c ff 3a 2c ff 00 00 fb ef 1c ff fc f6 4c ff 14"),
    ] {
        check(body, code);
    }
    check(
        "Dim s As String\ns = True & \"x\"",
        "63 38 ff 3a 28 ff 00 00 fb ef 18 ff 60 31 48 ff 35 18 ff 14",
    );
}

#[test]
fn a_named_constant_is_the_constant_of_its_type() {
    for (declaration, body, code) in [
        ("Const K As Long = 7", "x = v + K", "04 6c ff fe c1 4c ff 07 00 00 00 fb 94 3c ff fc f6 5c ff 14"),
        ("Const K As Byte = 7", "x = v = K", "04 6c ff fe 3d 4c ff 07 00 5d fb 2f 3c ff fc f6 5c ff 14"),
        (
            "Const K As Double = 1.5",
            "x = v + K",
            "04 6c ff fe c4 4c ff 00 00 00 00 00 00 f8 3f fb 94 3c ff fc f6 5c ff 14",
        ),
        (
            "Const K As String = \"a\"",
            "x = v & K",
            "04 6c ff 3a 4c ff 00 00 fb ef 3c ff fc f6 5c ff 14",
        ),
    ] {
        check_source(&format!("{declaration}\nSub S()\nDim v, x\n{body}\nEnd Sub\n"), code);
    }
}

#[test]
fn a_join_of_two_constant_strings_is_made_at_run_time_and_owned() {
    check(
        "x = v & (\"a\" & \"b\")",
        "04 6c ff 1b 00 00 1b 01 00 2a 46 3c ff fb ef 2c ff fc f6 4c ff 35 3c ff 14",
    );
}

#[test]
fn record_fields_and_function_results_are_converted_like_other_numbers() {
    check_source(
        "Type T\na As Long\nEnd Type\nSub S()\nDim t As T, v, x\nx = v + t.a\nEnd Sub\n",
        "04 68 ff 6c 78 ff fd 69 48 ff fb 94 38 ff fc f6 58 ff 14",
    );
    let function = "Function F() As Double\nEnd Function";
    for call in ["F()", "F"] {
        let source = format!("Sub S()\nDim v, x\nx = v + {call}\nEnd Sub\n{function}\n");
        let lowered = lower(&source);
        assert_eq!(
            lowered.module().procs[0].code.to_vec(),
            bytes("04 6c ff 0a 00 00 00 00 fd 6b 4c ff fb 94 3c ff fc f6 5c ff 14"),
            "{source}"
        );
    }
}

#[test]
fn conversions_and_comparisons_of_variables_make_computed_numbers() {
    for (body, code) in [
        ("x = v + CLng(i)", "04 6c ff 6b 4a ff e7 fd 69 34 ff fb 94 24 ff fc f6 4c ff 14"),
        ("x = v + Len(s)", "04 6c ff 6c 44 ff 4a fd 69 34 ff fb 94 24 ff fc f6 4c ff 14"),
        (
            "x = v + (s = \"a\")",
            "04 6c ff 6c 44 ff 1b 00 00 fb 30 fd f8 34 ff fb 94 24 ff fc f6 4c ff 35 34 ff 14",
        ),
    ] {
        check(&format!("Dim i As Integer, s As String\n{body}"), code);
    }
}

#[test]
fn a_number_assigned_to_a_variant_is_converted_and_moved() {
    for (body, code) in [
        ("x = 100000", "fe c1 3c ff a0 86 01 00 fc f6 4c ff 14"),
        ("x = 1.5", "fe c4 3c ff 00 00 00 00 00 00 f8 3f fc f6 4c ff 14"),
        ("x = -1.5", "fa 00 00 00 00 00 00 f8 3f b9 fd 6b 3c ff fc f6 4c ff 14"),
        ("x = 1 + 2", "28 3c ff 03 00 fc f6 4c ff 14"),
        ("Dim i As Integer\nx = i", "6b 4a ff 44 38 ff fc f6 4c ff 14"),
        ("Dim i As Integer\nx = i + 1", "6b 4a ff f4 01 a9 44 38 ff fc f6 4c ff 14"),
        ("Dim d As Double\nx = d", "6f 44 ff fd 6b 34 ff fc f6 4c ff 14"),
    ] {
        check(body, code);
    }
}

#[test]
fn floating_constants_are_compared_at_run_time() {
    check(
        "Dim b As Boolean\nb = 1.5 > 2.5",
        "fa 00 00 00 00 00 00 f8 3f fa 00 00 00 00 00 00 04 40 dc 70 4a ff 14",
    );
}

#[test]
fn a_long_join_keeps_its_inner_string_until_the_statement_ends() {
    check(
        "Dim s As String, t As String\nx = v & (s & t & s)",
        "04 6c ff 6c 48 ff 6c 44 ff 2a 23 40 ff 6c 48 ff 2a 46 30 ff fb ef 20 ff fc f6 4c ff \
         2f 40 ff 35 30 ff 14",
    );
}

#[test]
fn a_number_converted_by_cstr_is_owned_by_the_variant_made_of_it() {
    check(
        "Dim l As Long\nx = CStr(l) & v",
        "6c 48 ff fb fe 46 38 ff 04 6c ff fb ef 28 ff fc f6 4c ff 35 38 ff 14",
    );
}

#[test]
fn a_number_joined_inside_an_operand_is_converted_into_a_string_temporary() {
    check(
        "Dim l As Long\nx = v & (l & \"a\")",
        "04 6c ff 6c 48 ff fb fe 23 44 ff 1b 00 00 2a 46 34 ff fb ef 24 ff fc f6 4c ff \
         2f 44 ff 35 34 ff 14",
    );
}

#[test]
fn a_returned_string_is_owned_by_the_variant_made_of_it() {
    check_source(
        "Sub S()\nDim v, x\nx = v & F()\nEnd Sub\nFunction F() As String\nEnd Function\n",
        "04 6c ff 0b 00 00 00 00 46 4c ff fb ef 3c ff fc f6 5c ff 35 4c ff 14",
    );
}

#[test]
fn an_operands_strings_are_placed_before_a_nested_operator_that_follows_it() {
    check(
        "Dim s As String\nx = (s & s & s) & (v & w)",
        "6c 48 ff 6c 48 ff 2a 23 44 ff 6c 48 ff 2a 46 24 ff 04 6c ff 04 5c ff fb ef 34 ff \
         fb ef 14 ff fc f6 4c ff 2f 44 ff 36 04 00 24 ff 34 ff 14",
    );
}

#[test]
fn the_right_operand_is_evaluated_before_the_left_one_is_converted() {
    check(
        "Dim l As Long, s As String\nx = l & (v & (s & s & s))",
        "6c 48 ff fd 69 10 ff 04 6c ff 6c 44 ff 6c 44 ff 2a 23 40 ff 6c 44 ff 2a 46 30 ff \
         fb ef 20 ff fb ef 00 ff fc f6 4c ff 2f 40 ff 36 04 00 30 ff 20 ff 14",
    );
}

#[test]
fn both_operands_strings_are_placed_in_the_order_they_are_written() {
    check(
        "Dim s As String\nx = (v & (s & s & s)) & (s & s & s)",
        "04 6c ff 6c 48 ff 6c 48 ff 2a 23 44 ff 6c 48 ff 2a 46 34 ff fb ef 24 ff \
         6c 48 ff 6c 48 ff 2a 23 20 ff 6c 48 ff 2a 46 10 ff fb ef 00 ff fc f6 4c ff \
         32 04 00 44 ff 20 ff 36 06 00 34 ff 24 ff 10 ff 14",
    );
}

#[test]
fn a_join_that_is_a_string_assigned_to_a_variant_is_refused() {
    for body in [
        "Dim s As String\nx = (s & s & s) & (s & s & s)",
        "Dim s As String, l As Long\nx = l & (s & s & s)",
        "Dim s As String\nx = \"a\" & (s & s & s)",
    ] {
        refused(body, LowerErrorKind::UnsupportedNode);
    }
}

#[test]
fn a_fixed_length_string_operand_is_refused() {
    refused("Dim f As String * 4\nx = v & f", LowerErrorKind::UnsupportedType);
}
