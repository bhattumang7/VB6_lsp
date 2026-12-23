//! What may stand in the target and in the arguments of a statement, and what may share the line
//! of an `ElseIf`.

mod common;
use common::{body_shapes, offset_of, parse, parse_kind};
use vb6_syntax::frontend::parser::ModuleKind;

const EXPECTED: u32 = 0x9c6f;
const SYNTAX_ERROR: u32 = 0x9c70;

fn check_reads(body: &str, shapes: &[&str]) {
    let p = parse(&format!("Sub S()\n{body}\nEnd Sub\n"));
    assert_eq!(p.found, vec![], "{body}");
    assert_eq!(body_shapes(&p), shapes, "{body}");
}

fn check_refused(body: &str, code: u32, at: &str, nth: usize) {
    let src = format!("Sub S()\n{body}\nEnd Sub\n");
    let found = parse(&src).found;
    assert_eq!(found.len(), 1, "{body}: {found:?}");
    let start = offset_of(&src, body, 0);
    assert_eq!((found[0].0, found[0].1), (code, start + offset_of(body, at, nth)), "{body}");
}

#[test]
fn a_remark_on_the_line_of_an_elseif_needs_a_colon() {
    let elseif = |line: &str| format!("If a Then\nElseIf q Then{line}\nEnd If");
    check_refused(&elseif(" x = 1 Rem c"), EXPECTED, "Rem", 0);
    check_refused(&elseif(" Rem c"), SYNTAX_ERROR, "Rem", 0);
    check_reads(&elseif(" x = 1: Rem c"), &["(if a {} (if q {(= x Int(1))} -))"]);
    check_reads(&elseif(" x = 1: y = 2 Rem c"), &["(if a {} (if q {(= x Int(1)) (= y Int(2))} -))"]);
    check_reads(&elseif(" If c Then x = 1 Rem c"), &["(if a {} (if q {(if c {(= x Int(1))} -)} -))"]);
    // In a single-line `If` no colon is needed.
    check_reads("If a Then x = 1 Rem c", &["(if a {(= x Int(1))} -)"]);
    check_reads("If a Then x = 1 Else x = 2 Rem c", &["(if a {(= x Int(1))} {(= x Int(2))})"]);
}

#[test]
fn an_elseif_with_a_statement_may_follow_a_colon() {
    check_reads(
        "If a Then\nx = 1: ElseIf q Then y = 2\nEnd If",
        &["(if a {(= x Int(1))} (if q {(= y Int(2))} -))"],
    );
    for line in ["ElseIf q Then", "ElseIf q Then: y = 2", "ElseIf q Then ' c"] {
        check_refused(&format!("If a Then\nx = 1: {line}\nEnd If"), 0x9c71, "ElseIf", 0);
    }
}

#[test]
fn address_of_takes_a_name_with_brackets_inside() {
    check_reads("foo AddressOf a(1).bar", &["(callstmt foo [(addressof (dot (call a [Int(1)]) bar))])"]);
    check_reads("foo AddressOf a!q.bar", &["(callstmt foo [(addressof (dot (bang a q) bar))])"]);
    check_reads("foo AddressOf a.bar", &["(callstmt foo [(addressof (dot a bar))])"]);
    check_reads("foo AddressOf a(1) + 1", &["(callstmt foo [(addressof (Add (call a [Int(1)]) Int(1)))])"]);
    check_refused("foo AddressOf a(1)", SYNTAX_ERROR, "(", 0);
    check_refused("foo AddressOf a.q(1)", SYNTAX_ERROR, "(", 0);
    check_refused("foo AddressOf a!b", SYNTAX_ERROR, "!", 0);
}

#[test]
fn an_access_word_and_shared_are_followed_by_a_variable() {
    for access in ["Public", "Private"] {
        let src = format!("{access} Shared WithEvents x As y\n");
        let p = parse_kind(&src, ModuleKind::Class);
        assert_eq!(p.found, vec![(EXPECTED, offset_of(&src, "WithEvents", 0), 10)], "{access}");
        assert_eq!(p.messages, ["Expected: identifier"], "{access}");
    }
    let p = parse_kind("Dim Shared WithEvents x As y\n", ModuleKind::Class);
    assert_eq!(p.found, vec![]);
    assert_eq!(p.show(p.top[0]), "{(item x withevents bounds=- type=(usertype y -) init=-)}");
    let p = parse("Public Shared x As Long\n");
    assert_eq!(p.found, vec![]);
    assert_eq!(p.show(p.top[0]), "{(item x bounds=- type=type3 init=-)}");
}

#[test]
fn no_brackets_follow_a_group_with_a_special_argument_in_a_target() {
    for body in [
        "foo(a:=1)(2) = 5",
        "foo(, 1)(2) = 5",
        "foo(AddressOf q)(2) = 5",
        "foo(1)(a:=1)(2) = 5",
        "Set foo(a:=1)(2) = y",
        "Let foo(, 1)(2) = 5",
        ".foo(a:=1)(2) = 5",
    ] {
        check_refused(body, SYNTAX_ERROR, "(2)", 0);
    }
    // The argument may stand anywhere before the two groups.
    check_refused("foo(a:=1).x(2)(3) = 5", SYNTAX_ERROR, "(3)", 0);
    check_reads("foo(1)(2) = 5", &["(= (call (call foo [Int(1)]) [Int(2)]) Int(5))"]);
    check_reads("foo(1)(a:=2) = 5", &["(= (call (call foo [Int(1)]) [(named a Int(2))]) Int(5))"]);
    check_reads("foo(a:=1).x(2) = 5", &["(= (call (dot (call foo [(named a Int(1))]) x) [Int(2)]) Int(5))"]);
    check_reads("Set .foo(a:=1)(2) = y", &["(set (call (call (dot <with> foo) [(named a Int(1))]) [Int(2)]) y)"]);
    check_reads("y = foo(a:=1)(2)", &["(= y (call (call foo [(named a Int(1))]) [Int(2)]))"]);
}

#[test]
fn special_arguments_may_stand_in_an_assigned_target_and_before_a_member() {
    // How each argument was passed is not in the tree, only that the statement reads.
    check_reads("foo.x(ByVal 1) = 5", &["(= (call (dot foo x) [Int(1)]) Int(5))"]);
    check_reads("foo(ByVal 1).x = 5", &["(= (dot (call foo [Int(1)]) x) Int(5))"]);
    check_reads("foo(ByVal 1).x 5", &["(callstmt (dot (call foo [Int(1)]) x) [Int(5)])"]);
    check_reads("foo(ByVal 1).x", &["(dot (call foo [Int(1)]) x)"]);
    check_reads("foo(1, ByVal 2).x", &["(dot (call foo [Int(1) Int(2)]) x)"]);
    check_reads("foo(a:=1).x 5", &["(callstmt (dot (call foo [(named a Int(1))]) x) [Int(5)])"]);
    check_reads("foo(, 1).x", &["(dot (call foo [<missing> Int(1)]) x)"]);
    check_reads("foo(AddressOf q) = 5", &["(= (call foo [(addressof q)]) Int(5))"]);
    // Brackets at the end of the target are refused, whichever group holds the argument.
    check_refused("foo.x(ByVal 1)", SYNTAX_ERROR, "ByVal", 0);
    check_refused("foo(ByVal 1).x(2)", SYNTAX_ERROR, "ByVal", 0);
    check_refused("foo(a:=1).x(2)", SYNTAX_ERROR, "a:=", 0);
    let src = "Sub S()\nfoo(, 1).x(2)\nEnd Sub\n";
    assert_eq!(parse(src).found, vec![(SYNTAX_ERROR, offset_of(src, "x(2)", 0) + 4, 0)]);
}

#[test]
fn an_argument_after_a_named_one_is_not_omitted() {
    check_refused("foo q:=2, , c:=3", SYNTAX_ERROR, ",", 1);
    check_refused("y = foo(q:=2, , c:=3)", SYNTAX_ERROR, ",", 1);
    check_refused("Call foo(q:=2, , c:=3)", SYNTAX_ERROR, ",", 1);
    check_reads("foo , , c:=3", &["(callstmt foo [<missing> <missing> (named c Int(3))])"]);
    check_reads("foo q:=2, c:=3", &["(callstmt foo [(named q Int(2)) (named c Int(3))])"]);
}

#[test]
fn set_and_let_do_not_assign_to_array() {
    check_refused("Set Array(1) = y", SYNTAX_ERROR, "Array", 0);
    check_refused("Let Array(1) = y", SYNTAX_ERROR, "Array", 0);
}
