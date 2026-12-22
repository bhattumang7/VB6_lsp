//! Binary operators on operands of different types: what each operand is
//! converted to, the order they are pushed in and what follows the operator.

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
    refused("Dim a, b, c\nc = a + b", LowerErrorKind::UnsupportedNode);
    refused("Dim a, c\nc = a & \"x\"", LowerErrorKind::UnsupportedNode);
    refused("Dim a, b\nDim r As Boolean\nr = a = b", LowerErrorKind::UnsupportedNode);
    refused("Dim o As Object\nDim l As Long\nl = o + 1", LowerErrorKind::UnsupportedType);
}

#[test]
fn negations_that_convert_or_fold_are_refused() {
    refused("Dim x As Double\nx = -1.5", LowerErrorKind::UnsupportedType);
    refused("Dim s As String\ns = -s", LowerErrorKind::UnsupportedType);
    refused("Dim y As Byte\ny = -y", LowerErrorKind::UnsupportedType);
    refused("Dim x As Double\nx = Not x", LowerErrorKind::UnsupportedType);
}

// A `Boolean` or a date joined with a `String` is a `Variant`: the operands are
// made into `Variant`s, the join into a temporary `Variant` whose string the
// target takes, and that temporary is released.

#[test]
fn a_boolean_joined_with_a_string_is_joined_as_variants() {
    check(
        "Dim s As String, b As Boolean\ns = b & \"x\"",
        "6b 76 ff fd f8 64 ff 3a 54 ff 00 00 fb ef 44 ff 60 31 78 ff 35 44 ff 14",
    );
    check(
        "Dim s As String\ns = True & s",
        "63 68 ff 6c 78 ff 46 58 ff fb ef 48 ff 60 31 78 ff 35 48 ff 14",
    );
}

#[test]
fn a_string_joined_with_a_date_is_joined_as_variants() {
    check(
        "Dim s As String, d As Date\ns = s & d",
        "6c 78 ff 46 60 ff 6f 70 ff fd fb 50 ff fb ef 40 ff 60 31 78 ff 35 40 ff 14",
    );
}

#[test]
fn each_join_of_a_chain_has_a_temporary_released_after_the_statement() {
    check(
        "Dim s As String, b As Boolean\ns = \"a\" & b & \"c\"",
        "3a 64 ff 00 00 6b 76 ff fd f8 54 ff fb ef 44 ff 3a 34 ff 01 00 fb ef 24 ff \
         60 31 78 ff 36 04 00 44 ff 24 ff 14",
    );
}

#[test]
fn every_kind_of_constant_is_made_a_variant_in_its_own_way() {
    check(
        "Dim s As String, b As Boolean\n\
         s = b & \"x\" & 5 & 100000 & 1.5 & 2.5! & 3@ & #1/2/2000# & False",
        "6b 76 ff fd f8 64 ff 3a 54 ff 00 00 fb ef 44 ff \
         28 34 ff 05 00 fb ef 24 ff \
         fe c1 14 ff a0 86 01 00 fb ef 04 ff \
         fe c4 f4 fe 00 00 00 00 00 00 f8 3f fb ef e4 fe \
         fe c2 d4 fe 00 00 20 40 fb ef c4 fe \
         fe c3 b4 fe 30 75 00 00 00 00 00 00 fb ef a4 fe \
         fe c5 94 fe 00 00 00 00 e0 d5 e1 40 fb ef 84 fe \
         fc 66 74 fe fb ef 64 fe \
         60 31 78 ff 36 10 00 44 ff 24 ff 04 ff e4 fe c4 fe a4 fe 84 fe 64 fe 14",
    );
}

#[test]
fn every_type_of_variable_is_made_a_variant_in_its_own_way() {
    check(
        "Dim s As String, b As Boolean, y As Byte, i As Integer, l As Long\n\
         s = b & \"x\" & y & i & l",
        "6b 76 ff fd f8 5c ff 3a 4c ff 00 00 fb ef 3c ff \
         fc e0 74 ff fd 67 2c ff fb ef 1c ff \
         6b 72 ff 44 0c ff fb ef fc fe \
         6c 6c ff fd 69 ec fe fb ef dc fe \
         60 31 78 ff 36 08 00 3c ff 1c ff fc fe dc fe 14",
    );
    check(
        "Dim s As String, b As Boolean, f As Single, x As Double, c As Currency\n\
         s = b & \"x\" & f & x & c",
        "6b 76 ff fd f8 50 ff 3a 40 ff 00 00 fb ef 30 ff \
         6e 70 ff fd 6a 20 ff fb ef 10 ff \
         6f 68 ff fd 6b 00 ff fb ef f0 fe \
         6d 60 ff 3f e0 fe fb ef d0 fe \
         60 31 78 ff 36 08 00 30 ff 10 ff f0 fe d0 fe 14",
    );
}

#[test]
fn a_variant_variable_is_joined_where_it_stands() {
    check("Dim s As String, v As Variant\ns = v & \"x\"", "04 68 ff 3a 58 ff 00 00 fb ef 48 ff 60 31 78 ff 35 48 ff 14");
    check("Dim s As String, v As Variant, w As Variant\ns = v & w", "04 68 ff 04 58 ff fb ef 48 ff 60 31 78 ff 35 48 ff 14");
    check("Dim s As String, b As Boolean, v As Variant\ns = b & v", "6b 76 ff fd f8 54 ff 04 64 ff fb ef 44 ff 60 31 78 ff 35 44 ff 14");
}

#[test]
fn a_variant_parameter_or_module_variable_is_joined_where_it_stands() {
    let code = |source: &str| lower(source).module().procs[0].code.to_vec();
    assert_eq!(code("Sub S(v As Variant)\nDim s As String\ns = v & v\nEnd Sub\n"), bytes("6c 0c 00 6c 0c 00 fb ef 68 ff 60 31 78 ff 35 68 ff 14"));
    assert_eq!(code("Sub S(ByVal v As Variant)\nDim s As String\ns = v & v\nEnd Sub\n"), bytes("04 0c 00 04 0c 00 fb ef 68 ff 60 31 78 ff 35 68 ff 14"));
    assert_eq!(code("Dim v As Variant\nSub S()\nDim s As String\ns = v & v\nEnd Sub\n"), bytes("07 08 00 00 00 07 08 00 00 00 fb ef 68 ff 60 31 78 ff 35 68 ff 14"));
}

#[test]
fn variant_joins_without_an_implemented_form_are_refused() {
    // Another destination than a `String` variable.
    refused("Dim v, b As Boolean\nv = b & \"x\"", LowerErrorKind::UnsupportedNode);
    refused("Dim l As Long, b As Boolean\nl = b & \"x\"", LowerErrorKind::UnsupportedNode);
    // Two constants.
    refused("Dim s As String\ns = True & \"x\"", LowerErrorKind::UnsupportedNode);
    // An operand that is neither a constant, a variable nor a join.
    refused(
        "Dim s As String, b As Boolean\ns = s & s & b",
        LowerErrorKind::UnsupportedNode,
    );
    refused("Dim b As Boolean\nCall T(b & \"x\")", LowerErrorKind::UnsupportedNode);
}

#[test]
fn an_array_of_fixed_length_strings_is_not_laid_out_as_one_string() {
    refused("Dim a(1) As String * 5", LowerErrorKind::UnsupportedType);
    refused("Dim a() As String * 5", LowerErrorKind::UnsupportedType);
}
