//! A procedure whose closing line is missing ends where the next procedure begins, and lines that
//! stand outside the block they belong to.

mod common;
use common::{offset_of, parse, parse_kind, Parsed};
use vb6_syntax::frontend::ast::{ExprNode, ProcKind};
use vb6_syntax::frontend::parser::ModuleKind;

const EXPECTED: u32 = 0x9c6f;
const SYNTAX_ERROR: u32 = 0x9c70;
const MUST_BE_FIRST: u32 = 0x9c71;
const OUTSIDE_PROCEDURE: u32 = 0x9c73;
const INSIDE_PROCEDURE: u32 = 0x9c74;
const OUTSIDE_TYPE: u32 = 0x9c75;
const INSIDE_TYPE: u32 = 0x9c76;
const EXPECTED_END_SUB: u32 = 0x9c8f;
const AFTER_END_OF_PROCEDURE: u32 = 0x9c91;
const ATTRIBUTE_IN_PROCEDURE: u32 = 0x9cd3;
const INSIDE_ENUM: u32 = 0xdeff;
const OUTSIDE_ENUM: u32 = 0xe356;

/// The kind, name and number of statements of each top-level procedure.
fn procedures(p: &Parsed) -> Vec<(ProcKind, String, usize)> {
    p.top
        .iter()
        .map(|id| {
            let ExprNode::ProcDecl { kind, name, body, .. } = p.node(*id) else { panic!("not a procedure") };
            (*kind, p.name(*name).to_string(), p.block(*body).len())
        })
        .collect()
}

#[test]
fn a_procedure_header_ends_an_unfinished_procedure() {
    for (header, end, kind) in [
        ("Sub B()", "End Sub", ProcKind::Sub),
        ("Private Sub B()", "End Sub", ProcKind::Sub),
        ("Static Function B() As Long", "End Function", ProcKind::Function),
        ("Public Static Sub B()", "End Sub", ProcKind::Sub),
        ("Property Get B() As Long", "End Property", ProcKind::PropGet),
        ("Private Property Let B(v As Long)", "End Property", ProcKind::PropLet),
    ] {
        for line_break in ["\n", "\r\n"] {
            let src = ["Sub A()", "x = 1", header, "y = 2", end, ""].join(line_break);
            let p = parse(&src);
            // The first procedure ends with the line before the header.
            let end_of_line = offset_of(&src, "x = 1", 0) + 5;
            assert_eq!(p.found, vec![(EXPECTED_END_SUB, end_of_line, 0)], "{src}");
            assert_eq!(procedures(&p), [(ProcKind::Sub, "A".to_string(), 1), (kind, "B".to_string(), 1)], "{src}");
        }
    }
}

#[test]
fn a_blank_line_before_the_header_belongs_to_the_unfinished_procedure() {
    let src = "Sub A()\nx = 1\n\nSub B()\nEnd Sub\n";
    assert_eq!(parse(src).found, vec![(EXPECTED_END_SUB, 14, 0)]);
}

#[test]
fn friend_begins_a_procedure_in_an_object_module_only() {
    let src = "Sub A()\nx = 1\nFriend Sub B()\nEnd Sub\n";
    let p = parse_kind(src, ModuleKind::Class);
    assert_eq!(p.found, vec![(EXPECTED_END_SUB, 13, 0)]);
    assert_eq!(procedures(&p), [(ProcKind::Sub, "A".to_string(), 1), (ProcKind::Sub, "B".to_string(), 0)]);
    assert_eq!(parse(src).found[0].0, SYNTAX_ERROR);
}

#[test]
fn property_as_a_name_does_not_end_the_procedure() {
    let p = parse("Sub A()\nProperty = 1\nProperty.x = 1\nEnd Sub\n");
    assert_eq!(p.found, vec![]);
    assert_eq!(procedures(&p), [(ProcKind::Sub, "A".to_string(), 2)]);
}

fn in_procedure(line: &str, code: u32) {
    let src = format!("Sub S()\n{line}\nx = 1\nEnd Sub\n");
    let p = parse(&src);
    assert_eq!(p.found.iter().map(|d| (d.0, d.1)).collect::<Vec<_>>(), [(code, 8)], "{line}");
    assert_eq!(procedures(&p), [(ProcKind::Sub, "S".to_string(), 1)], "{line}");
}

#[test]
fn declarations_a_procedure_cannot_hold() {
    in_procedure("Declare Sub D Lib \"k\" ()", AFTER_END_OF_PROCEDURE);
    in_procedure("Private Declare Sub D Lib \"k\" ()", AFTER_END_OF_PROCEDURE);
    in_procedure("Public Event E()", INSIDE_PROCEDURE);
    in_procedure("Static Private q", ATTRIBUTE_IN_PROCEDURE);
    in_procedure("Private q", ATTRIBUTE_IN_PROCEDURE);
    in_procedure("End Enum", INSIDE_PROCEDURE);
    in_procedure("End Type", INSIDE_PROCEDURE);
}

#[test]
fn a_remark_after_a_colon_is_not_a_comment_on_the_closing_line() {
    let src = "Sub S()\nEnd Sub: Rem c\n";
    assert_eq!(parse(src).found, vec![(AFTER_END_OF_PROCEDURE, offset_of(src, "Rem", 0), 5)]);
}

#[test]
fn statements_outside_a_procedure() {
    for line in [
        "End", "Case 1", "Else", "ElseIf True Then", "End If", "End With", "End Select", "End Sub", "End Function",
        "End Property", "Loop", "Next", "Wend", "Randomize", "ChDir \"a\"", "Load f", "Unload f", "Date = x", "Me.Caption = \"a\"",
        "PSet (1, 1)", "Circle (1, 1), 2", "Scale (1, 1)-(2, 2)",
    ] {
        let p = parse(&format!("{line}\nDim after\n"));
        assert_eq!(p.found.iter().map(|d| (d.0, d.1)).collect::<Vec<_>>(), [(OUTSIDE_PROCEDURE, 0)], "{line}");
        assert_eq!(p.top.len(), 1, "{line}");
        assert_eq!(p.show(p.top[0]), "{(item after bounds=- type=- init=-)}", "{line}");
    }
    assert_eq!(parse("End Enum\n").found, vec![(OUTSIDE_ENUM, 0, 3)]);
}

#[test]
fn a_statement_that_does_not_read_is_reported_as_it_is() {
    let p = parse("LSet x y\n");
    assert_eq!((p.found.clone(), p.messages[0].as_str()), (vec![(EXPECTED, 7, 1)], "Expected: ="));
}

#[test]
fn a_member_line_outside_a_type() {
    for line in ["i As Long", "i As New Collection", "n(1) As Long", "n() As Integer", "n(1 To 2)", "Text As Long"] {
        let len = line.find([' ', '(']).unwrap() as u32;
        assert_eq!(parse(&format!("{line}\n")).found, vec![(OUTSIDE_TYPE, 0, len)], "{line}");
        assert_eq!(parse(&format!("Sub S()\n{line}\nEnd Sub\n")).found, vec![(OUTSIDE_TYPE, 8, len)], "{line}");
    }
    // `As` names an argument here.
    assert_eq!(parse("Sub S()\nT 1, As:=1\nEnd Sub\n").found, vec![]);
}

#[test]
fn a_label_before_a_header() {
    for (line, header) in [
        ("10: Sub A()", "Sub"),
        ("10 Sub A()", "Sub"),
        ("Here: Sub A()", "Sub"),
        ("Here: Public Sub A()", "Public"),
    ] {
        let src = format!("{line}\nEnd Sub\n");
        let p = parse(&src);
        assert_eq!(p.found, vec![(MUST_BE_FIRST, offset_of(&src, header, 0), header.len() as u32)], "{line}");
        assert_eq!(procedures(&p), [(ProcKind::Sub, "A".to_string(), 0)], "{line}");
    }
}

#[test]
fn a_wrong_line_in_a_type_is_reported_alone() {
    for line in ["Call Foo", "Const k = 1", "End", "Next"] {
        let p = parse(&format!("Type T\n{line}\nEnd Type\n"));
        assert_eq!(p.found.iter().map(|d| (d.0, d.1)).collect::<Vec<_>>(), [(INSIDE_TYPE, 7)], "{line}");
        assert_eq!(p.top.len(), 1, "{line}");
        assert_eq!(p.show(p.top[0]), "(Type T )", "{line}");
    }
    let message = |line: &str| parse(&format!("Type T\n{line}\nEnd Type\n")).messages;
    assert_eq!(message("LSet x y"), ["Expected: ="]);
    assert_eq!(message("5 As Long"), ["Expected: label or statement or end of statement"]);
    assert_eq!(message("+ As Long"), ["Expected: line number or label or statement or end of statement"]);
    assert_eq!(message("Foo a:=1, 2"), ["Expected: named parameter"]);
    assert_eq!(message("a!b As Long"), ["Expected: ="]);
    assert_eq!(message("x = a."), ["Expected: identifier or bracketed expression"]);
    // A type with nothing in it at all.
    assert_eq!(message(""), ["User-defined type without members not allowed"]);
}

#[test]
fn a_wrong_line_in_an_enum() {
    let found = |line: &str| {
        let p = parse(&format!("Enum E\nA\n{line}\nEnd Enum\n"));
        (p.found.iter().map(|d| d.0).collect::<Vec<_>>(), p.messages)
    };
    for line in ["B, C", "B.C", "B.C = 1", "Call Foo"] {
        assert_eq!(found(line).0, [INSIDE_ENUM], "{line}");
    }
    assert_eq!(found("Exit").1, ["Expected: Do or For or Sub or Function or Property"]);
    assert_eq!(found("Debug.x").1, ["Expected: Print or ? or Assert"]);
    assert_eq!(found("Go").1, ["Expected: To"]);
    let after_end = "Expected: If or Select or Sub or Function or Property or Type or With or Enum or end of statement";
    assert_eq!(found("End = 1").1, [after_end]);
    assert_eq!(found("End").0, [INSIDE_ENUM]);
}

#[test]
fn which_of_two_rules_is_broken_first() {
    let src = "Option Base 0\nDim a(3) As Long\nOption Base 1\n";
    assert_eq!(parse(src).messages, ["Array already dimensioned"]);
    let first = |src: &str, kind| parse_kind(src, kind).messages.first().cloned().unwrap_or_default();
    let std = ModuleKind::Standard;
    assert_eq!(first("Sub F(Optional ByVal a() As Long)\nEnd Sub\n", std), "Array argument must be ByRef");
    assert_eq!(first("Property Let F(Optional a, b, c)\nEnd Property\n", std), "Expected: )");
    assert_eq!(first("Sub F(Optional a, b)\nEnd Sub\n", std), "Expected: Optional");
    assert_eq!(first("Const c As Collection = 1\n", std), "Expected: type name");
    assert_eq!(first("Dim s As String * 5#\n", std), "Expected: identifier");
    assert_eq!(first("Dim a, .b\n", std), "Expected: end of statement");
    assert_eq!(first("Const k = Left(1\n", std), "Expected: list separator or )");
    assert_eq!(first("Private WithEvents o$ As Class1\n", ModuleKind::Class), "Expected: As");
    assert_eq!(first("Private Event A()\n", ModuleKind::Class), "Expected: Sub or Function or Property");
}
