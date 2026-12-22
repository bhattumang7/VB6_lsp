//! Every statement, and every clause of an `If` or a `Select Case`, says where its text is.

use vb6_syntax::frontend::ast::{ExprArena, ExprNode, NodeId};
use vb6_syntax::frontend::parser::Parser;
use vb6_syntax::frontend::scanner::ScannerContext;

/// The texts of the statements in the body of the only procedure, blocks followed by what they
/// hold.
fn texts(body: &str) -> Vec<String> {
    let src = format!("Sub S()\n{body}\nEnd Sub\n");
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, src.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert_eq!(parser.diagnostics.items().len(), 0, "{body}");
    let ExprNode::ProcDecl { body, .. } = arena.get(top[0]) else { panic!("a procedure") };
    let mut out = Vec::new();
    let mut list = |id: NodeId| {
        let span = parser.node_spans.get(id);
        out.push(src[span.start as usize..(span.start + span.len) as usize].to_string());
    };
    walk(&arena, *body, &mut list);
    out
}

fn walk(arena: &ExprArena, id: NodeId, list: &mut impl FnMut(NodeId)) {
    match arena.get(id) {
        ExprNode::Block { stmts } => {
            for s in stmts {
                list(*s);
                walk(arena, *s, list);
            }
        }
        ExprNode::If { then_body, else_body, .. } => {
            walk(arena, *then_body, list);
            if let Some(other) = else_body {
                if matches!(arena.get(*other), ExprNode::If { .. }) {
                    list(*other);
                }
                walk(arena, *other, list);
            }
        }
        ExprNode::SelectCase { cases, .. } => {
            for c in cases {
                list(*c);
                walk(arena, *c, list);
            }
        }
        ExprNode::CaseBlock { body, .. }
        | ExprNode::CaseElse { body }
        | ExprNode::With { body, .. }
        | ExprNode::For { body, .. }
        | ExprNode::ForEach { body, .. } => walk(arena, *body, list),
        _ => {}
    }
}

#[test]
fn a_statement_runs_from_its_first_word_to_its_last() {
    assert_eq!(texts("  x = 1 + 2 ' c\n f a, b"), vec!["x = 1 + 2", "f a, b"]);
    assert_eq!(texts("x = 1: y = 2 :z = 3"), vec!["x = 1", "y = 2", "z = 3"]);
    assert_eq!(texts("x = 1 + _\n  2"), vec!["x = 1 + _\n  2"]);
    assert_eq!(texts("ReDim a(1)\nExit Sub\nGoSub 10\n10 x = 1")[..3], ["ReDim a(1)", "a", "Exit Sub"]);
}

#[test]
fn a_block_runs_to_its_closing_words() {
    assert_eq!(texts("For i = 1 To 2\nx = i\nNext i\ny = 1"), vec!["For i = 1 To 2\nx = i\nNext i", "x = i", "y = 1"]);
    assert_eq!(texts("With a\n.b = 1\nEnd With"), vec!["With a\n.b = 1\nEnd With", ".b = 1"]);
}

#[test]
fn the_clauses_of_an_if_have_their_own_text() {
    assert_eq!(
        texts("If a Then\nx = 1\nElseIf b Then\nx = 2\nElseIf c Then\nx = 3\nElse\nx = 4\nEnd If"),
        vec![
            "If a Then\nx = 1\nElseIf b Then\nx = 2\nElseIf c Then\nx = 3\nElse\nx = 4\nEnd If",
            "x = 1",
            "ElseIf b Then\nx = 2",
            "x = 2",
            "ElseIf c Then\nx = 3",
            "x = 3",
            "x = 4",
        ]
    );
    assert_eq!(texts("If a Then x = 1 Else y = 2"), vec!["If a Then x = 1 Else y = 2", "x = 1", "y = 2"]);
}

#[test]
fn the_clauses_of_a_select_have_their_own_text() {
    assert_eq!(
        texts("Select Case a\nCase 1, 2\nx = 1\nCase Else\nx = 2\nEnd Select"),
        vec![
            "Select Case a\nCase 1, 2\nx = 1\nCase Else\nx = 2\nEnd Select",
            "Case 1, 2\nx = 1",
            "x = 1",
            "Case Else\nx = 2",
            "x = 2",
        ]
    );
}
