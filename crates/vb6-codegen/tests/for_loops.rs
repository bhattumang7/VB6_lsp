//! `For` loops over each counter type: the instructions, the values pushed for
//! them and the temporaries they hold.

mod common;

use common::{bytes, lower};
use vb6_codegen::{LowerErrorKind, ProcedureFrame, TemporaryKind, TemporaryList};

fn list(kind: TemporaryKind, held: bool, offsets: &[i16]) -> TemporaryList {
    TemporaryList { kind, held, offsets: offsets.to_vec() }
}

/// The first procedure's code, frame low and temporaries.
fn compiled(body: &str) -> (Vec<u8>, i16, Vec<TemporaryList>) {
    let lowered = lower(&format!("Sub S()\n{body}\nEnd Sub\n"));
    let module = lowered.module();
    let ProcedureFrame::Laid(info) = &module.frames[0] else {
        panic!("{:?}", module.frames[0]);
    };
    (module.procs[0].code.to_vec(), info.frame_low, info.temporaries.clone())
}

fn refused(source: &str) -> LowerErrorKind {
    lower(source).result.expect_err("refused")
}

#[track_caller]
fn check(body: &str, code: &str, low: i16, lists: &[TemporaryList]) {
    assert_eq!(compiled(body), (bytes(code), low, lists.to_vec()), "{body}");
}

#[test]
fn a_byte_counter_holds_two_short_temporaries() {
    check(
        "Dim i As Byte\nFor i = 1 To 2\nNext",
        "f4 01 fc 0d 04 7a ff f4 02 fc 0d fe 62 76 ff 1a 00 04 7a ff fe 78 76 ff 11 00 14",
        -138,
        &[list(TemporaryKind::Short, true, &[-136, -138])],
    );
}

#[test]
fn an_integer_counter_with_a_step() {
    check(
        "Dim i As Integer\nFor i = 1 To 2 Step 3\nNext",
        "f4 01 04 7a ff f4 02 f4 03 fe 6b 76 ff 17 00 04 7a ff 65 76 ff 0f 00 14",
        -138,
        &[list(TemporaryKind::Short, true, &[-136, -138])],
    );
}

#[test]
fn single_values_are_converted_and_the_temporaries_are_four_bytes() {
    check(
        "Dim i As Single\nFor i = 1 To 2\nNext",
        "f4 01 eb 04 78 ff f4 02 eb fe 65 70 ff 17 00 04 78 ff 68 70 ff 0f 00 14",
        -144,
        &[list(TemporaryKind::Long, true, &[-140, -144])],
    );
}

#[test]
fn a_double_counter_with_a_negative_step() {
    check(
        "Dim i As Double\nFor i = 1 To 2 Step -1\nNext",
        "f4 01 eb 04 74 ff f4 02 eb f4 ff eb fe 6e 64 ff 1a 00 04 74 ff 69 64 ff 12 00 14",
        -156,
        &[list(TemporaryKind::Eight, true, &[-148, -156])],
    );
}

#[test]
fn a_date_counter_uses_the_double_loop() {
    check(
        "Dim i As Date\nFor i = 1 To 2\nNext",
        "f4 01 eb f2 04 74 ff f4 02 eb f2 fe 66 64 ff 19 00 04 74 ff 69 64 ff 11 00 14",
        -156,
        &[list(TemporaryKind::Eight, true, &[-148, -156])],
    );
}

#[test]
fn a_currency_counter() {
    check(
        "Dim i As Currency\nFor i = 1 To 2\nNext",
        "f4 01 ef 04 74 ff f4 02 ef fe 67 64 ff 17 00 04 74 ff 6a 64 ff 0f 00 14",
        -156,
        &[list(TemporaryKind::Eight, true, &[-148, -156])],
    );
}

#[test]
fn a_variant_counter_creates_a_temporary_for_the_implied_step() {
    check(
        "Dim i As Variant\nFor i = 1 To 2\nNext",
        "28 3c ff 01 00 04 6c ff 28 4c ff 02 00 fe 68 1c ff 1c 00 04 6c ff fe 7e 1c ff 13 00 14",
        -228,
        &[
            list(TemporaryKind::PlainVariant, false, &[-164, -180, -196]),
            list(TemporaryKind::Variant, true, &[-212, -228]),
        ],
    );
}

#[test]
fn a_variant_counter_boxes_a_long_start_and_a_negated_step() {
    check(
        "Dim i As Variant\nDim n As Long\nFor i = n To 2 Step -1\nNext",
        "6c 68 ff fd 69 38 ff 04 6c ff 28 48 ff 02 00 28 58 ff ff ff \
         fe 70 18 ff 23 00 04 6c ff fe 86 18 ff 1a 00 14",
        -232,
        &[
            list(TemporaryKind::PlainVariant, false, &[-168, -184, -200]),
            list(TemporaryKind::Variant, true, &[-216, -232]),
        ],
    );
}

#[test]
fn a_start_of_another_type_is_converted_to_the_counters() {
    check(
        "Dim i As Long\nDim n As Integer\nFor i = n To 2\nNext",
        "6b 76 ff e7 04 78 ff f5 02 00 00 00 fe 64 6c ff 1a 00 04 78 ff 66 6c ff 12 00 14",
        -148,
        &[list(TemporaryKind::Long, true, &[-144, -148])],
    );
}

#[test]
fn a_by_reference_counter_pushes_the_address_it_holds() {
    let lowered = lower("Sub S(i As Integer)\nFor i = 1 To 2\nNext\nEnd Sub\n");
    assert_eq!(
        lowered.module().procs[0].code.to_vec(),
        bytes("f4 01 6c 0c 00 f4 02 fe 63 78 ff 15 00 6c 0c 00 64 78 ff 0d 00 14")
    );
}

#[test]
fn a_string_or_boolean_cannot_count() {
    for ty in ["String", "Boolean", "Object"] {
        let source = format!("Sub S()\nDim i As {ty}\nFor i = 1 To 2\nNext\nEnd Sub\n");
        assert_eq!(refused(&source), LowerErrorKind::UnsupportedType, "{ty}");
    }
}

#[test]
fn variant_variables_are_pushed_without_temporaries_of_their_own() {
    // The start is converted into a temporary; the limit and step are read
    // from the variable.
    check(
        "Dim i, a\nFor i = 1 To a Step a\nNext",
        "28 4c ff 01 00 04 6c ff 04 5c ff 04 5c ff fe 70 2c ff 1d 00 04 6c ff fe 86 2c ff 14 00 14",
        -212,
        &[
            list(TemporaryKind::PlainVariant, false, &[-180]),
            list(TemporaryKind::Variant, true, &[-196, -212]),
        ],
    );
}

#[test]
fn a_module_level_variant_as_start_and_limit() {
    let lowered = lower("Dim m\nSub S()\nDim i\nFor i = m To m\nNext\nEnd Sub\n");
    assert_eq!(
        lowered.module().procs[0].code.to_vec(),
        bytes(
            "07 08 00 00 00 04 6c ff 07 08 00 00 00 fe 68 3c ff 1c 00 \
             04 6c ff fe 7e 3c ff 13 00 14"
        )
    );
}

#[test]
fn a_byref_variant_as_a_for_value_is_refused() {
    assert_eq!(
        refused("Sub S(a)\nDim i\nFor i = a To 2\nNext\nEnd Sub\n"),
        LowerErrorKind::UnsupportedNode
    );
}
