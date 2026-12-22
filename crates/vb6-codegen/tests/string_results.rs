//! A `String` a procedure returns is a computed one: where it is only read, it
//! is kept in a temporary that the statement releases.

mod common;

use common::lower;
use vb6_codegen::LowerErrorKind;

fn source(body: &str) -> String {
    format!(
        "Function G() As String\nEnd Function\nFunction H(n As Long) As String\nEnd Function\n\
         Sub S()\nDim s As String, b(3) As String, l As Long\n{body}\nEnd Sub\n"
    )
}

#[track_caller]
fn check(body: &str, expected: &str) {
    let lowered = lower(&source(body));
    let code = lowered.module().procs.last().unwrap().code.to_vec();
    let hex: Vec<String> = code.iter().map(|byte| format!("{byte:02x}")).collect();
    assert_eq!(hex.join(" "), expected, "{body}");
}

#[test]
fn a_returned_string_is_an_operand_of_a_concatenation() {
    check("s = G() & \"a\"", "0b 00 00 00 00 23 54 ff 1b 01 00 2a 31 78 ff 2f 54 ff 14");
    check("s = G & \"a\"", "0b 00 00 00 00 23 54 ff 1b 01 00 2a 31 78 ff 2f 54 ff 14");
    check("s = \"a\" & G() & s", "1b 00 00 0b 01 00 00 00 23 54 ff 2a 23 50 ff 6c 78 ff 2a 31 78 ff 32 04 00 54 ff 50 ff 14");
    check("s = H(l) & s", "04 58 ff 0b 00 00 04 00 23 54 ff 6c 78 ff 2a 31 78 ff 2f 54 ff 14");
}

#[test]
fn a_returned_string_is_copied_into_an_element_from_a_temporary() {
    check("b(1) = G()", "0b 00 00 00 00 23 54 ff f5 01 00 00 00 04 60 ff 3b 2f 54 ff 14");
    check("b(1) = G() & s", "0b 00 00 00 00 23 54 ff 6c 78 ff 2a 23 50 ff f5 01 00 00 00 04 60 ff 3b 32 04 00 54 ff 50 ff 14");
}

#[test]
fn a_call_whose_argument_needs_a_temporary_is_refused() {
    for body in ["s = H(1) & s", "b(1) = H(1)"] {
        assert_eq!(lower(&source(body)).result.err(), Some(LowerErrorKind::UnsupportedNode), "{body}");
    }
}

/// A `Variant` a procedure returns is passed back through a temporary, which is
/// not implemented.
#[test]
fn a_returned_variant_is_refused() {
    let source = "Function F() As Variant\nEnd Function\nSub S()\nDim w As Variant\nw = F()\nEnd Sub\n";
    assert_eq!(lower(source).result.err(), Some(LowerErrorKind::UnsupportedNode));
}
