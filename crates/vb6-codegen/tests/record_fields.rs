//! Record fields read in expressions.

mod common;

use common::{bytes, lower};

#[track_caller]
fn check(body: &str, expected: &str) {
    let source = format!(
        "Type T\na As Integer\nb As Double\nc As Currency\nd As String\nEnd Type\n\
         Sub S()\nDim t As T, y As Double, s As String\n{body}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(expected), "{body}");
}

/// Each field of one expression is loaded as what it is itself, whichever was
/// named last.
#[test]
fn two_fields_of_different_types_in_one_expression() {
    check("y = t.a + t.b", "6b 64 ff eb 6f 68 ff ab 74 5c ff 14");
    check("y = t.b + t.a", "6f 68 ff 6b 64 ff eb ab 74 5c ff 14");
    check("y = t.c + t.a", "6d 70 ff 6b 64 ff ef ac ee 74 5c ff 14");
    check("s = t.d & t.a", "6c 78 ff 6b 64 ff fb fd 23 54 ff 2a 31 58 ff 2f 54 ff 14");
    check("t.a = t.b + t.c", "6f 68 ff f1 6d 70 ff ac e6 70 64 ff 14");
}
