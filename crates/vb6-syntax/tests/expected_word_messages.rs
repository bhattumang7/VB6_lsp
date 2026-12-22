//! An "Expected: ..." message names what may stand at that place. The first message of a line is
//! the one VB6 shows.

mod common;
use common::{offset_of, parse};

/// The first message of `line` and the text it points at (empty at the end of the line).
fn first(line: &str, at: &str) -> String {
    let src = format!("{line}\n");
    let p = parse(&src);
    assert!(!p.found.is_empty(), "{line}");
    let expected_at = if at.is_empty() { line.len() as u32 } else { offset_of(&src, at, 0) };
    assert_eq!(p.found[0].1, expected_at, "{line}: {:?}", p.messages);
    p.messages[0].clone()
}

#[test]
fn option_lines() {
    assert_eq!(first("Option Foo", "Foo"), "Expected: Base or Compare or Explicit or Private");
    assert_eq!(first("Option", ""), "Expected: Base or Compare or Explicit or Private");
    assert_eq!(first("Option Base 2", "2"), "Expected: 0 or 1");
}

#[test]
fn declare_and_property_lines() {
    assert_eq!(first("Declare Foo Lib \"a\"", "Foo"), "Expected: Sub or Function");
    assert_eq!(first("Declare Sub X Foo \"a\"", "Foo"), "Expected: Lib");
    assert_eq!(first("Property Foo()", "Foo"), "Expected: Get or Let or Set");
}

#[test]
fn def_lines() {
    assert_eq!(first("DefInt 1", "1"), "Expected: letter");
    assert_eq!(first("DefInt", ""), "Expected: letter");
    assert_eq!(first("DefInt AB", "AB"), "Expected: letter");
}

#[test]
fn type_clauses() {
    assert_eq!(first("Dim x As", ""), "Expected: New or type name");
    assert_eq!(first("Dim x As 5", "5"), "Expected: New or type name");
    assert_eq!(first("Dim x As New 5", "5"), "Expected: identifier");
    assert_eq!(first("Function F() As", ""), "Expected: type name");
    assert_eq!(first("Sub F(x As)", ")"), "Expected: type name");
    assert_eq!(first("Dim x As String *", ""), "Expected: identifier");
}

#[test]
fn constants_and_bounds() {
    assert_eq!(first("Const N", ""), "Expected: As or =");
    assert_eq!(first("Const N% As Integer = 7", "As"), "Expected: =");
    assert_eq!(first("Const N =", ""), "Expected: expression");
    assert_eq!(first("Dim x(", ""), "Expected: expression");
}

#[test]
fn parameter_lists() {
    assert_eq!(first("Sub F(x y)", "y"), "Expected: list separator or )");
    assert_eq!(first("Sub F(x = 5)", "="), "Expected: list separator or )");
}

#[test]
fn access_words_alone() {
    assert_eq!(first("Public", ""), "Expected: identifier");
    assert_eq!(first("Private 5", "5"), "Expected: identifier");
}

#[test]
fn no_message_shows_a_placeholder() {
    for text in ["x = 1 +", "x = * 5", "On Error Foo", "On x Foo", "x = (", "Get 1 2", "Call 5", "Debug.Foo"] {
        let p = parse(&format!("Sub S()\n    {text}\nEnd Sub\n"));
        assert!(!p.messages.is_empty(), "{text}");
        for message in &p.messages {
            assert!(!message.contains("<token>"), "{text}: {message}");
        }
    }
}

/// The messages for `text` in a procedure.
fn in_procedure(text: &str) -> Vec<String> {
    parse(&format!("Sub S()\n    {text}\nEnd Sub\n")).messages
}

#[test]
fn statements() {
    assert_eq!(in_procedure("Exit Foo")[0], "Expected: Do or For or Sub or Function or Property");
    assert_eq!(in_procedure("On Error Foo")[0], "Expected: GoTo or Resume");
    assert_eq!(in_procedure("On x Foo")[0], "Expected: Go");
    assert_eq!(in_procedure("Put 1 2")[0], "Expected: list separator");
    assert_eq!(in_procedure("Mid(s, 1 = \"a\"")[0], "Expected: list separator or )");
}

#[test]
fn what_may_begin_a_statement_depends_on_the_start_of_the_line() {
    assert_eq!(in_procedure("\"a\"")[0], "Expected: line number or label or statement or end of statement");
    assert_eq!(in_procedure("10 \"a\"")[0], "Expected: label or statement or end of statement");
    assert_eq!(in_procedure("Here: \"a\"")[0], "Expected: line number or statement or end of statement");
    assert_eq!(in_procedure("10 Here: \"a\"")[0], "Expected: statement or end of statement");
    assert_eq!(in_procedure("10 x = 1\n    \"a\"")[0], "Expected: line number or label or statement or end of statement");
}
