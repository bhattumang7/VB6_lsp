//! `LBound` and `UBound`: the array, the dimension, then the instruction.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

#[track_caller]
fn check(source: &str, expected: &str) {
    let lowered = lower(source);
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(expected), "{source}");
}

#[track_caller]
fn refused(source: &str, kind: LowerErrorKind) {
    assert_eq!(lower(source).result.expect_err(source), kind, "{source}");
}

#[test]
fn an_omitted_dimension_is_the_first() {
    for ty in [
        "Byte", "Boolean", "Integer", "Long", "Single", "Double", "Currency", "Date", "String",
        "Variant", "Object",
    ] {
        let declare = format!("Dim a() As {ty}, x As Long\n");
        check(
            &format!("Sub S()\n{declare}x = UBound(a)\nEnd Sub\n"),
            "6c 78 ff f4 01 fc cb 71 74 ff 14",
        );
        check(
            &format!("Sub S()\n{declare}x = LBound(a)\nEnd Sub\n"),
            "6c 78 ff f4 01 4c 71 74 ff 14",
        );
    }
}

#[test]
fn a_dimension_is_an_integer() {
    check(
        "Sub S()\nDim a() As Long, x As Long\nx = UBound(a, 2)\nEnd Sub\n",
        "6c 78 ff f4 02 fc cb 71 74 ff 14",
    );
    check(
        "Sub S()\nDim a() As Long, x As Long, d As Integer\nx = LBound(a, d)\nEnd Sub\n",
        "6c 78 ff 6b 72 ff 4c 71 74 ff 14",
    );
    check(
        "Sub S()\nDim a() As Long, x As Long, d As Long\nx = UBound(a, d)\nEnd Sub\n",
        "6c 78 ff 6c 70 ff e4 fc cb 71 74 ff 14",
    );
    check(
        "Sub S()\nDim a() As Long, x As Long, d As Variant\nx = UBound(a, d)\nEnd Sub\n",
        "6c 78 ff 04 64 ff 55 fc cb 71 74 ff 14",
    );
}

/// An array of declared size is the variable itself, so its address is taken.
#[test]
fn an_array_of_declared_size_is_named_by_its_address() {
    check(
        "Sub S()\nDim a(3) As Long, x As Long\nx = LBound(a, 2)\nEnd Sub\n",
        "04 64 ff f4 02 4c 71 5c ff 14",
    );
    check(
        "Dim a(3) As String\nSub S()\nDim x As Long\nx = UBound(a)\nEnd Sub\n",
        "07 08 00 04 00 f4 01 fc cb 71 78 ff 14",
    );
}

#[test]
fn a_dynamic_array_of_the_module_and_an_array_parameter() {
    check(
        "Dim a() As Long\nSub S()\nDim x As Long\nx = UBound(a)\nEnd Sub\n",
        "94 08 00 00 00 f4 01 fc cb 71 78 ff 14",
    );
    check(
        "Sub S(a() As Long)\nDim x As Long\nx = UBound(a)\nEnd Sub\n",
        "80 0c 00 f4 01 fc cb 71 78 ff 14",
    );
}

/// The array a `Variant` holds is taken from the variable's address.
#[test]
fn a_variant_holding_an_array() {
    check(
        "Sub S()\nDim v As Variant, x As Long\nx = UBound(v)\nEnd Sub\n",
        "04 6c ff fc 35 49 f4 01 fc cb 71 68 ff 14",
    );
    check(
        "Sub S(v As Variant)\nDim x As Long\nx = UBound(v)\nEnd Sub\n",
        "6c 0c 00 fc 35 49 f4 01 fc cb 71 78 ff 14",
    );
    check(
        "Sub S(ByVal v As Variant)\nDim x As Long\nx = LBound(v, 2)\nEnd Sub\n",
        "04 0c 00 fc 35 49 f4 02 4c 71 78 ff 14",
    );
    check(
        "Dim v As Variant\nSub S()\nDim x As Long\nx = UBound(v)\nEnd Sub\n",
        "07 08 00 00 00 fc 35 49 f4 01 fc cb 71 78 ff 14",
    );
}

#[test]
fn both_bounds_of_a_for_loop() {
    check(
        "Sub S()\nDim a() As Long, x As Long\nFor x = LBound(a) To UBound(a)\nNext\nEnd Sub\n",
        "6c 78 ff f4 01 4c 04 74 ff 6c 78 ff f4 01 fc cb fe 64 6c ff 1e 00 \
         04 74 ff 66 6c ff 16 00 14",
    );
}

#[test]
fn a_bound_is_a_long_operand() {
    check(
        "Sub S()\nDim a() As Long, x As Long\nx = UBound(a) - LBound(a) + 1\nEnd Sub\n",
        "6c 78 ff f4 01 fc cb 6c 78 ff f4 01 4c ae f5 01 00 00 00 aa 71 74 ff 14",
    );
    check(
        "Sub S()\nDim a() As Long\nIf UBound(a) > 0 Then\nEnd If\nEnd Sub\n",
        "6c 78 ff f4 01 fc cb f5 00 00 00 00 db 1c 10 00 14",
    );
    check(
        "Sub S()\nDim a() As Long, x As Long\nx = -UBound(a)\nx = Abs(LBound(a))\nEnd Sub\n",
        "6c 78 ff f4 01 fc cb b8 71 74 ff 6c 78 ff f4 01 4c bc 71 74 ff 14",
    );
    check(
        "Sub S(v As Variant)\nDim d As Double\nd = UBound(v) / 2\nEnd Sub\n",
        "6c 0c 00 fc 35 49 f4 01 fc cb ec f4 02 eb b6 74 74 ff 14",
    );
    check(
        "Sub S()\nDim a() As Long, b() As Long, i As Long\ni = UBound(a, LBound(b))\nEnd Sub\n",
        "6c 78 ff 6c 74 ff f4 01 4c e4 fc cb 71 70 ff 14",
    );
}

#[test]
fn a_bound_is_converted_to_what_receives_it() {
    check(
        "Sub S()\nDim a() As Long, x As Integer\nx = UBound(a)\nEnd Sub\n",
        "6c 78 ff f4 01 fc cb e4 70 76 ff 14",
    );
    check(
        "Sub S()\nDim a() As Long, s As String\ns = UBound(a)\nEnd Sub\n",
        "6c 78 ff f4 01 fc cb fb fe 31 74 ff 14",
    );
    check(
        "Sub S()\nDim a() As Long, v As Variant\nv = UBound(a)\nEnd Sub\n",
        "6c 78 ff f4 01 fc cb fd 69 58 ff fc f6 68 ff 14",
    );
    check(
        "Sub S()\nDim a() As Long, v As Variant\nv = v + LBound(a)\nEnd Sub\n",
        "04 68 ff 6c 78 ff f4 01 4c fd 69 58 ff fb 94 48 ff fc f6 68 ff 14",
    );
}

#[test]
fn a_bound_as_a_bound_an_index_and_an_argument() {
    check(
        "Sub S()\nDim a() As Long, b(5) As Long\nReDim a(UBound(b))\nEnd Sub\n",
        "f5 00 00 00 00 04 60 ff f4 01 fc cb 04 78 ff fe 8e 01 00 03 00 04 00 80 00 14",
    );
    check(
        "Sub S()\nDim a() As Long\na(UBound(a)) = 1\nEnd Sub\n",
        "f5 01 00 00 00 6c 78 ff f4 01 fc cb 6c 78 ff a3 14",
    );
    check(
        "Sub S()\nDim a() As Long\nT UBound(a)\nEnd Sub\nSub T(ByVal n As Long)\nEnd Sub\n",
        "6c 78 ff f4 01 fc cb 0a 00 00 04 00 14",
    );
    check(
        "Sub S()\nDim a() As Long\nT UBound(a)\nEnd Sub\nSub T(n As Long)\nEnd Sub\n",
        "6c 78 ff f4 01 fc cb 59 74 ff 0a 00 00 04 00 14",
    );
}

#[test]
fn only_a_whole_variable_that_is_an_array_or_a_variant_is_bounded() {
    refused(
        "Sub S()\nDim x As Long\nx = UBound(x)\nEnd Sub\n",
        LowerErrorKind::UnsupportedType,
    );
    refused(
        "Sub S()\nStatic a() As Long\nDim x As Long\nx = UBound(a)\nEnd Sub\n",
        LowerErrorKind::UnsupportedType,
    );
    refused(
        "Sub S()\nDim a() As Long, x As Long\nx = UBound(a())\nEnd Sub\n",
        LowerErrorKind::UnsupportedNode,
    );
    refused(
        "Sub S()\nDim v(3) As Variant, x As Long\nx = UBound(v(1))\nEnd Sub\n",
        LowerErrorKind::UnsupportedNode,
    );
}
