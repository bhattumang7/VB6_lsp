//! Where a refused construct is reported.

mod common;

use common::lower;
use vb6_codegen::LowerErrorKind;

/// The kind of the refusal, the line it is on and the text of the token there.
fn refusal(source: &str) -> (LowerErrorKind, Option<(usize, &str)>) {
    let lowered = lower(source);
    let kind = lowered.result.expect_err(source);
    let place = lowered.error_span.map(|span| {
        let (start, end) = (span.start as usize, (span.start + span.len) as usize);
        (source[..start].matches('\n').count() + 1, &source[start..end])
    });
    (kind, place)
}

#[test]
fn an_assignment_is_reported_on_its_line() {
    assert_eq!(
        refusal("Sub S()\nDim o As Object\nDim l As Long\nl = 1\nl = o\nEnd Sub\n"),
        (LowerErrorKind::UnsupportedType, Some((5, "l = o")))
    );
}

#[test]
fn a_statement_inside_a_block_is_reported_on_its_own_line() {
    assert_eq!(
        refusal(
            "Sub S()\nDim b As Boolean, o As Object, l As Long\nIf b Then\nFor l = 1 To 2\nl = o\nNext\nEnd If\nEnd Sub\n"
        ),
        (LowerErrorKind::UnsupportedType, Some((5, "l = o")))
    );
}

#[test]
fn a_case_clause_is_reported_on_its_case_line() {
    assert_eq!(
        refusal(
            "Sub S()\nDim l As Long, o As Object\nSelect Case l\nCase 1\nl = 2\nCase o\nl = 3\nEnd Select\nEnd Sub\n"
        ),
        (LowerErrorKind::UnsupportedType, Some((6, "o")))
    );
}

#[test]
fn a_parameter_array_is_reported_at_the_parameter() {
    assert_eq!(
        refusal("Sub S()\nEnd Sub\nSub T(ParamArray a())\nEnd Sub\n"),
        (LowerErrorKind::UnsupportedNode, Some((3, "a")))
    );
}

#[test]
fn module_data_that_is_too_large_has_no_position() {
    assert_eq!(
        refusal(
            "Private Type R\ns As String * 32000\nEnd Type\n\
             Private a As R\nPrivate b As Long\nPrivate c As R\n"
        ),
        (LowerErrorKind::DataTooLarge, None)
    );
}

#[test]
fn a_line_number_out_of_range_has_no_position() {
    assert_eq!(
        refusal("Sub S()\nDim l As Long\n70000 l = 1\nEnd Sub\n"),
        (LowerErrorKind::LineNumberOutOfRange, None)
    );
}

#[test]
fn a_local_used_before_its_declaration_is_reported_at_the_use() {
    assert_eq!(
        refusal("Sub S()\nDim a As Long\na = b\nDim b As Long\nEnd Sub\n"),
        (LowerErrorKind::UnsupportedNode, Some((3, "b")))
    );
}

/// A procedure of `count` assignments, between an empty one.
fn assignments(count: usize) -> String {
    format!("Sub S()\nDim l As Long\n{}End Sub\n", "l = 1\n".repeat(count))
}

#[test]
fn code_up_to_the_limit_of_a_procedure_is_accepted_and_more_is_refused() {
    let size = |count| lower(&assignments(count)).result.expect("lowers").procs[0].code.len();
    let one = size(1);
    let each = size(2) - one;
    let most = 1 + (0xffe8 - one) / each;
    assert_eq!(size(most), one + (most - 1) * each);
    assert_eq!(refusal(&assignments(most + 1)), (LowerErrorKind::ProcedureTooLarge, None));
}
