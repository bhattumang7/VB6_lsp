//! Every error the parser reports has VB6's number and VB6's text.

mod common;
use common::parse_kind;
use vb6_syntax::frontend::diagnostics::{
    message_for_code, ERR_INVALID_ATTRIBUTE_IN_PROCEDURE, ERR_INVALID_NEW_KEYWORD, ERR_PUBLIC_MEMBER_NOT_ALLOWED,
    ERR_PUBLIC_TYPE_IN_PRIVATE_MODULE, ERR_TOO_MANY_LINE_CONTINUATIONS, ERR_TYPE_CHARACTER_MISMATCH,
};
use vb6_syntax::frontend::parser::ModuleKind;

const PUBLIC_MEMBER: &str = "Constants, fixed-length strings, arrays, user-defined types and Declare statements \
                             not allowed as Public members of object modules";

#[test]
fn error_numbers() {
    assert_eq!(ERR_TYPE_CHARACTER_MISMATCH, 40102);
    assert_eq!(ERR_TOO_MANY_LINE_CONTINUATIONS, 40192);
}

#[test]
fn errors_with_a_text() {
    assert_eq!(message_for_code(ERR_PUBLIC_MEMBER_NOT_ALLOWED), Some(PUBLIC_MEMBER));
    assert_eq!(message_for_code(ERR_INVALID_NEW_KEYWORD), Some("Invalid use of New keyword"));
    assert_eq!(message_for_code(ERR_INVALID_ATTRIBUTE_IN_PROCEDURE), Some("Invalid attribute in Sub or Function"));
    assert_eq!(
        message_for_code(ERR_PUBLIC_TYPE_IN_PRIVATE_MODULE),
        Some("Cannot define a Public user-defined type within a private object module")
    );
}

#[test]
fn the_text_reaches_the_reported_error() {
    for (src, message) in [
        ("Public Items(5) As Long\n", PUBLIC_MEMBER),
        ("Public Const Limit = 1\n", PUBLIC_MEMBER),
        ("Public Label As String * 5\n", PUBLIC_MEMBER),
        ("Public Declare Sub S Lib \"a\" ()\n", PUBLIC_MEMBER),
        ("Dim WithEvents Source As New Class1\n", "Invalid use of New keyword"),
        ("Sub S()\nPrivate Const Limit = 1\nEnd Sub\n", "Invalid attribute in Sub or Function"),
    ] {
        assert_eq!(parse_kind(src, ModuleKind::Class).messages, [message], "{src}");
    }
}
