//! A bracketed word that begins a statement is that statement, also where it closes or divides a
//! block, ends a procedure or begins a declaration of the module, unless what follows makes it a
//! name.

mod common;
use common::{body_shapes, offset_of, parse, parse_kind, show, Parsed};
use vb6_syntax::frontend::parser::ModuleKind;

fn tops(p: &Parsed) -> Vec<String> {
    p.top.iter().map(|n| show(p, *n)).collect()
}

fn in_sub(body: &str) -> Parsed {
    parse(&format!("Sub S()\n{body}\nEnd Sub\n"))
}

#[test]
fn the_words_that_close_and_divide_blocks() {
    for (body, shape) in [
        ("If a Then\nx = 1\n[End] If", "(if a {(= x Int(1))} -)"),
        ("If a Then\nx = 1\n[EndIf]", "(if a {(= x Int(1))} -)"),
        ("If a Then\nx = 1\n[Else]\nx = 2\nEnd If", "(if a {(= x Int(1))} {(= x Int(2))})"),
        ("If a Then\nx = 1\n[ElseIf] q Then\nx = 2\nEnd If", "(if a {(= x Int(1))} (if q {(= x Int(2))} -))"),
        ("Do\nx = 1\n[Loop]", "(do Inf - {(= x Int(1))})"),
        ("Do\nx = 1\n[Loop] While a", "(do PostWhile a {(= x Int(1))})"),
        ("While a\nx = 1\n[Wend]", "(while a {(= x Int(1))})"),
        ("For i = 1 To 2\nx = 1\n[Next]", "(for i Int(1) Int(2) - {(= x Int(1))} next=-)"),
        ("For i = 1 To 2\nx = 1\n[Next] i", "(for i Int(1) Int(2) - {(= x Int(1))} next=i)"),
        ("With a\nx = 1\n[End] With", "(with a {(= x Int(1))})"),
        (
            "Select Case a\n[Case] 1\nx = 1\n[Case] Else\nx = 2\n[End] Select",
            "(select a pre=[] (case Int(1) {(= x Int(1))}) (caseelse {(= x Int(2))}))",
        ),
    ] {
        let p = in_sub(body);
        assert_eq!(p.found, vec![], "{body}");
        assert_eq!(body_shapes(&p), [shape], "{body}");
    }
}

#[test]
fn the_end_of_a_procedure() {
    for (src, shape) in [
        ("Sub A()\nx = 1\n[End] Sub\n", "(proc Sub A params=[] ret=- {(= x Int(1))})"),
        ("Function A()\nx = 1\n[End] Function\n", "(proc Function A params=[] ret=- {(= x Int(1))})"),
        ("Property Get A()\nExit [Property]\nEnd [Property]\n", "(proc PropGet A params=[] ret=- {(exit Property)})"),
        ("Property Get A()\nx = 1\n[End] [Property]\n", "(proc PropGet A params=[] ret=- {(= x Int(1))})"),
    ] {
        let p = parse(src);
        assert_eq!(p.found, vec![], "{src}");
        assert_eq!(tops(&p), [shape], "{src}");
    }
}

#[test]
fn the_words_that_begin_a_declaration_of_the_module() {
    for (bracketed, bare) in [
        ("[Dim] q\n", "Dim q\n"),
        ("[Const] q = 1\n", "Const q = 1\n"),
        ("[Option] Explicit\n", "Option Explicit\n"),
        ("[DefInt] A\n", "DefInt A\n"),
        ("[Private] q\n", "Private q\n"),
        ("[Public] q\n", "Public q\n"),
        ("[Global] q\n", "Global q\n"),
        ("[Private] Sub A()\nEnd Sub\n", "Private Sub A()\nEnd Sub\n"),
        ("[Static] Sub A()\nEnd Sub\n", "Static Sub A()\nEnd Sub\n"),
        ("[Sub] A()\nEnd Sub\n", "Sub A()\nEnd Sub\n"),
        ("[Function] A()\nEnd Function\n", "Function A()\nEnd Function\n"),
        ("[Property] Get A()\nEnd Property\n", "Property Get A()\nEnd Property\n"),
        ("[Declare] Sub A Lib \"a\" ()\n", "Declare Sub A Lib \"a\" ()\n"),
        ("[Type] T\nx As Long\n[End] Type\n", "Type T\nx As Long\nEnd Type\n"),
        ("[Enum] E\nx\n[End] Enum\n", "Enum E\nx\nEnd Enum\n"),
        ("[Attribute] VB_Name = \"a\"\n", "Attribute VB_Name = \"a\"\n"),
    ] {
        let (p, plain) = (parse(bracketed), parse(bare));
        assert_eq!(plain.found, vec![], "{bare}");
        assert_eq!(p.found, vec![], "{bracketed}");
        assert_eq!(plain.top.len(), 1, "{bare}");
        assert_eq!(tops(&p), tops(&plain), "{bracketed}");
    }
    let p = parse("[Dim] q\n");
    assert_eq!(tops(&p), ["{(item q bounds=- type=- init=-)}"]);
}

#[test]
fn the_words_that_begin_a_declaration_of_a_class() {
    for (bracketed, bare) in [
        ("[Friend] Sub A()\nEnd Sub\n", "Friend Sub A()\nEnd Sub\n"),
        ("[Event] A()\n", "Event A()\n"),
    ] {
        let (p, plain) = (parse_kind(bracketed, ModuleKind::Class), parse_kind(bare, ModuleKind::Class));
        assert_eq!(plain.found, vec![], "{bare}");
        assert_eq!(p.found, vec![], "{bracketed}");
        assert_eq!(tops(&p), tops(&plain), "{bracketed}");
    }
    assert_eq!(parse_kind("[Implements] A\n", ModuleKind::Class).found, vec![]);
}

#[test]
fn property_after_access_words_may_be_bracketed() {
    for head in ["Public", "Private", "Friend", "Static", "Public Static", "Static Private", "[Public]"] {
        let modifier = if head.contains("Static") { "static " } else { "" };
        let shape = format!("({modifier}proc PropGet A params=[] ret=- {{}})");
        // The second procedure shows that the word also ends the one before it.
        let src = format!("{head} [Property] Get A()\nEnd Property\n{head} [Property] Get B()\nEnd Property\n");
        let p = parse_kind(&src, ModuleKind::Class);
        assert_eq!(p.found, vec![], "{head}");
        assert_eq!(tops(&p), [shape.clone(), shape.replace(" A ", " B ")], "{head}");
    }
}

#[test]
fn other_words_after_access_words_and_end_are_names() {
    for (src, at) in [
        ("Public [Sub] A()\n", "[Sub]"),
        ("Private [Function] A()\n", "[Function]"),
        ("Sub S()\nIf a Then\nEnd [If]\nEnd If\nEnd Sub\n", "[If]"),
        ("Sub S()\nEnd [Sub]\nEnd Sub\n", "[Sub]"),
        ("Sub S()\nExit [Sub]\nEnd Sub\n", "[Sub]"),
    ] {
        let found = parse(src).found;
        assert_eq!(found.len(), 1, "{src}: {found:?}");
        assert_eq!((found[0].0, found[0].1), (0x9c6f, offset_of(src, at, 0)), "{src}");
    }
}

#[test]
fn what_follows_makes_the_word_a_name() {
    for (body, shape) in [
        ("[Loop] = 1", "(= Loop Int(1))"),
        ("[Next].x = 1", "(= (dot Next x) Int(1))"),
        ("[Case]!x = 1", "(= (bang Case x) Int(1))"),
        ("[Wend]:", "(label name Wend)"),
    ] {
        let p = in_sub(body);
        assert_eq!(p.found, vec![], "{body}");
        assert_eq!(body_shapes(&p), [shape], "{body}");
    }
    // After a colon there is no label: the word is the statement.
    let p = in_sub("Do\nx = 1: [Loop]: y = 2");
    assert_eq!(p.found, vec![]);
    assert_eq!(body_shapes(&p), ["(do Inf - {(= x Int(1))})", "(= y Int(2))"]);
}

#[test]
fn a_word_with_no_block_to_close_is_reported() {
    for (body, code) in [("[Loop]", 0x9c99), ("[Next]", 0x9c98), ("[Else]", 0x9c96)] {
        let src = format!("Sub S()\n{body}\nEnd Sub\n");
        assert_eq!(parse(&src).found, vec![(code, offset_of(&src, body, 0), body.len() as u32)], "{body}");
    }
}
