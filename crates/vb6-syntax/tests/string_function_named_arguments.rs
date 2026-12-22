//! `String` and `String$` take their two arguments by name. The other built-in functions with
//! brackets of their own take a name only for an argument after the first.

mod common;
use common::{offset_of, parse};
use vb6_syntax::frontend::ast::ExprNode;

/// The value of `x = <text>`, spelled out.
fn value(text: &str) -> String {
    let p = parse(&format!("Sub S()\n    x = {text}\nEnd Sub\n"));
    assert_eq!(p.found, vec![], "{text}");
    let body = p.proc_body(0);
    assert_eq!(body.len(), 1, "{text}");
    let ExprNode::Assign { target, value } = p.node(body[0]) else { panic!("not an assignment: {text}") };
    assert_eq!(p.show(*target), "x", "{text}");
    p.show(*value)
}

#[test]
fn both_arguments_of_string_may_be_named() {
    assert_eq!(value("String(Number:=3, Character:=\"a\")"), "(call String [(named Number 3%) (named Character \"a\")])");
    assert_eq!(value("String$(Number:=3, Character:=\"a\")"), "(call String$ [(named Number 3%) (named Character \"a\")])");
}

#[test]
fn the_second_argument_alone_may_be_named() {
    assert_eq!(value("String(3, Character:=\"a\")"), "(call String [3% (named Character \"a\")])");
    assert_eq!(value("String$(3, Character:=\"a\")"), "(call String$ [3% (named Character \"a\")])");
}

#[test]
fn string_still_needs_two_arguments() {
    for text in ["String(Number:=3)", "String$(Number:=3)", "String(Number:=3, Character:=\"a\", 5)"] {
        let src = format!("Sub S()\n    x = {text}\nEnd Sub\n");
        let p = parse(&src);
        assert_eq!(p.found.first().map(|d| (d.0, d.1)), Some((0x9c70, offset_of(&src, "String", 0))), "{text}");
    }
}
