//! Expressions nested as deep as a line can hold them are read on any thread, however small its
//! stack.

mod common;
use common::{parse, Parsed};
use vb6_syntax::frontend::ast::{AstLit, ExprNode, NodeId};

/// A procedure of one statement, `x = value`, continued over lines that each fit in a piece.
fn assignment(value: &str) -> Parsed {
    let lines: Vec<&str> = value.as_bytes().chunks(1000).map(|line| std::str::from_utf8(line).unwrap()).collect();
    parse(&format!("Sub S()\nx = {}\nEnd Sub\n", lines.join(" _\n")))
}

/// The value of the one statement of the procedure.
fn assigned(p: &Parsed) -> NodeId {
    assert_eq!(p.found, vec![]);
    assert_eq!(p.top.len(), 1);
    let body = p.proc_body(0);
    assert_eq!(body.len(), 1);
    let ExprNode::Assign { target, value } = p.node(body[0]) else { panic!("not an assignment") };
    assert_eq!(p.show(*target), "x");
    *value
}

fn assert_is_one(p: &Parsed, id: NodeId) {
    assert!(matches!(p.node(id), ExprNode::Literal { lit: AstLit::Int(1) }), "{}", p.show(id));
}

#[test]
fn brackets_nested_five_thousand_deep() {
    const DEPTH: usize = 5000;
    let p = assignment(&format!("{}1{}", "(".repeat(DEPTH), ")".repeat(DEPTH)));
    let mut id = assigned(&p);
    for level in 0..DEPTH {
        let ExprNode::Paren { inner } = p.node(id) else { panic!("no bracket at level {level}") };
        id = *inner;
    }
    assert_is_one(&p, id);
}

#[test]
fn calls_nested_five_thousand_deep() {
    const DEPTH: usize = 5000;
    let p = assignment(&format!("{}1{}", "f(".repeat(DEPTH), ")".repeat(DEPTH)));
    let mut id = assigned(&p);
    for level in 0..DEPTH {
        let ExprNode::Call { func, args } = p.node(id) else { panic!("no call at level {level}") };
        assert_eq!(p.show(*func), "f", "level {level}");
        let ExprNode::ArgList { args } = p.node(*args) else { panic!("no arguments at level {level}") };
        assert_eq!(args.len(), 1, "level {level}");
        id = args[0];
    }
    assert_is_one(&p, id);
}
