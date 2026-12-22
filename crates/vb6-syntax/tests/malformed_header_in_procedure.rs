//! A line in a procedure that begins like a declaration but does not read as one is a line with
//! a syntax error; the procedure goes on.

mod common;
use common::{body_shapes, offset_of, parse, parse_kind};
use vb6_syntax::frontend::parser::ModuleKind;

const SYNTAX: u32 = 0x9c70;
const EXPECTED_END_SUB: u32 = 0x9c8f;

#[test]
fn the_procedure_goes_on_after_the_line() {
    for line in ["Function", "Sub", "Sub 5", "Sub A(", "Function F() As", "Public 5", "Private Sub", "Property Get", "Declare", "DefInt",
        "Type", "Enum", "Option", "Option Base 2", "Option Explicit Foo", "Event E()", "Public Event E()"] {
        let src = format!("Sub S()\nx = 1\n{line}\ny = 2\nEnd Sub\n");
        let p = parse(&src);
        let first = line.split(' ').next().unwrap();
        assert_eq!(p.found, vec![(SYNTAX, offset_of(&src, &format!("\n{line}\n"), 0) + 1, first.len() as u32)], "{line}");
        assert_eq!(p.top.len(), 1, "{line}");
        assert_eq!(body_shapes(&p), vec!["(= x Int(1))", "(= y Int(2))"], "{line}");
    }
}

#[test]
fn a_header_that_reads_ends_the_procedure() {
    let src = "Sub S()\nx = 1\nFunction F() As Long\nEnd Function\n";
    let p = parse(src);
    assert_eq!(p.found, vec![(EXPECTED_END_SUB, offset_of(src, "\nFunction", 0), 0)]);
    assert_eq!(p.top.len(), 2);
}

#[test]
fn a_declaration_that_reads_is_reported_for_its_place() {
    for line in ["DefInt A-Z", "Option Base 1", "Option Explicit"] {
        let src = format!("Sub S()\n{line}\nEnd Sub\n");
        assert_eq!(parse(&src).found.iter().map(|d| (d.0, d.1)).collect::<Vec<_>>(), vec![(0x9c74, 8)], "{line}");
    }
}

#[test]
fn a_closing_line_with_more_on_it_is_only_a_syntax_error() {
    let src = "Sub S()\nEnd Property Get\n";
    assert_eq!(parse(src).found, vec![(SYNTAX, offset_of(src, "Get", 0), 3)]);
    let src = "Sub S()\nEnd Property\n";
    assert_eq!(parse(src).found, vec![(EXPECTED_END_SUB, offset_of(src, "End", 0), 3)]);
}

#[test]
fn global_is_unknown_in_an_object_module() {
    let src = "Sub S()\nGlobal q As Long\nEnd Sub\n";
    assert_eq!(parse(src).found, vec![(0x9cd3, 8, 6)]);
    assert_eq!(parse_kind(src, ModuleKind::Class).found, vec![(SYNTAX, 8, 6)]);
}

#[test]
fn an_event_is_known_to_an_object_module_only() {
    for line in ["Event E()", "Public Event E()"] {
        let src = format!("Sub S()\n{line}\nEnd Sub\n");
        let len = line.split(' ').next().unwrap().len() as u32;
        assert_eq!(parse_kind(&src, ModuleKind::Class).found, vec![(0x9c74, 8, len)], "{line}");
        assert_eq!(parse(&src).found, vec![(SYNTAX, 8, len)], "{line}");
    }
}

#[test]
fn a_static_friend_header_ends_the_procedure_in_any_module() {
    let src = "Sub S()\nStatic Friend Sub Q()\nEnd Sub\n";
    assert_eq!(parse_kind(src, ModuleKind::Class).found, vec![(EXPECTED_END_SUB, 7, 0)]);
    let p = parse(src);
    assert_eq!(p.found[0], (EXPECTED_END_SUB, 7, 0));
    assert_eq!(p.top.len(), 2);
}

#[test]
fn a_header_with_two_access_words_may_follow_a_procedure() {
    for (first, second) in [
        ("Static Friend Sub Q()", "Sub"),
        ("Friend Static Sub Q()", "Sub"),
        ("Static Private Function Q()", "Function"),
        ("Static Public Property Get Q()", "Property"),
        ("Private Static Property Get Q()", "Property"),
    ] {
        let src = format!("Sub S()\nEnd Sub\n{first}\nEnd {second}\n");
        let p = parse_kind(&src, ModuleKind::Class);
        assert_eq!(p.found, vec![], "{first}");
        assert_eq!(p.top.len(), 2, "{first}");
    }
}
