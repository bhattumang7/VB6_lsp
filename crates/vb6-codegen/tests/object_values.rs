//! An object used as a value is read through its default member, which has no
//! lowering yet: every such use is refused.

mod common;

use common::lower;
use vb6_codegen::LowerErrorKind;

fn refusal(body: &str) -> LowerErrorKind {
    let source = format!("Sub S()\nDim o As Object, n As Long, v As Variant\n{body}\nEnd Sub\n");
    lower(&source).result.expect_err(body)
}

#[test]
fn assignments_and_conditions() {
    for body in [
        "n = o",
        "n = (o)",
        "v = o",
        "v = (o)",
        "If o Then\nEnd If",
        "While o\nWend",
    ] {
        assert_eq!(refusal(body), LowerErrorKind::UnsupportedType, "{body}");
    }
}

#[test]
fn a_select_case_subject() {
    assert_eq!(refusal("Select Case o\nCase 1\nEnd Select"), LowerErrorKind::UnsupportedType);
}
