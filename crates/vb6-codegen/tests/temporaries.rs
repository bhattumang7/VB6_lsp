//! Hidden temporaries: where they are placed and which statements share them.

mod common;

use common::{bytes, lower};
use vb6_codegen::{ProcedureFrame, TemporaryKind, TemporaryList};

fn list(kind: TemporaryKind, held: bool, offsets: &[i16]) -> TemporaryList {
    TemporaryList { kind, held, offsets: offsets.to_vec() }
}

/// The frame's lowest offset and temporaries.
fn temporaries(source: &str) -> (i16, Vec<TemporaryList>) {
    let lowered = lower(source);
    match &lowered.module().frames[0] {
        ProcedureFrame::Laid(info) => (info.frame_low, info.temporaries.clone()),
        other => panic!("{other:?}"),
    }
}

#[test]
fn a_statement_takes_again_what_the_one_before_it_used() {
    let (low, lists) = temporaries("Sub S()\nDim v As Variant\nv = 1\nv = 2\nEnd Sub\n");
    assert_eq!(low, -164);
    assert_eq!(lists, [list(TemporaryKind::PlainVariant, false, &[-164])]);

    let lowered = lower("Sub S()\nDim v As Variant\nv = 1\nv = 2\nEnd Sub\n");
    assert_eq!(
        lowered.module().procs[0].code,
        bytes("28 5c ff 01 00 fc f6 6c ff 28 5c ff 02 00 fc f6 6c ff 14")
    );
}

#[test]
fn loop_limits_are_held_and_never_taken_again() {
    let (low, lists) = temporaries(
        "Sub S()\nDim i As Long\nFor i = 1 To 2\nNext\nFor i = 1 To 2\nNext\nEnd Sub\n",
    );
    assert_eq!(low, -152);
    assert_eq!(lists, [list(TemporaryKind::Long, true, &[-140, -144, -148, -152])]);
}

#[test]
fn temporaries_are_placed_in_the_order_they_are_first_needed() {
    let (low, lists) = temporaries(
        "Sub S()\nDim v As Variant\nDim i As Long\nv = 1\nFor i = 1 To 2\nv = 2\nNext\nEnd Sub\n",
    );
    let v_temp = -168;
    assert_eq!(low, v_temp - 8);
    assert_eq!(
        lists,
        [
            list(TemporaryKind::PlainVariant, false, &[v_temp]),
            list(TemporaryKind::Long, true, &[v_temp - 4, v_temp - 8]),
        ]
    );
}

#[test]
fn a_select_subject_is_held_by_its_type() {
    let (low, lists) = temporaries(
        "Sub S()\nDim d As Double\nSelect Case d\nCase 1\nEnd Select\nEnd Sub\n",
    );
    assert_eq!(low, -148);
    assert_eq!(lists, [list(TemporaryKind::Eight, true, &[-148])]);
}

#[test]
fn a_concatenation_keeps_its_intermediate_string_for_one_statement() {
    let source = "Sub S()\nDim a As String\nDim b As String\n\
                  a = a & b & a\nb = b & a & b\nEnd Sub\n";
    let (low, lists) = temporaries(source);
    assert_eq!(low, -144);
    assert_eq!(lists, [list(TemporaryKind::String, false, &[-144])]);
}

/// A join in a condition would have to be released ahead of the jump.
#[test]
fn a_join_in_a_loop_condition_is_refused() {
    let source = "Sub S()\nDim a As String\nDim b As String\nDo\na = a & b & a\n\
                  Loop While a & b & a = b\nEnd Sub\n";
    let lowered = common::lower(source);
    assert_eq!(lowered.result.err(), Some(vb6_codegen::LowerErrorKind::UnsupportedNode));
}

#[test]
fn an_omitted_argument_takes_a_temporary_that_owns_nothing_and_a_released_copy() {
    let source = "Sub S()\nDim a As String\nDim r As String\n\
                  r = Mid(a, 2)\nr = Mid(a, 2)\nEnd Sub\n";
    let (low, lists) = temporaries(source);
    // Boxed string, omitted value, its copy, the result: in that order.
    let first = -156;
    assert_eq!(low, first - 48);
    assert_eq!(
        lists,
        [
            list(TemporaryKind::Variant, false, &[first - 32, first - 48]),
            list(TemporaryKind::PlainVariant, false, &[first, first - 16]),
        ]
    );
}
