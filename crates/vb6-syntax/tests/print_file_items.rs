//! The exact tree of a `Print #` / `Write #` item list.

mod common;
use common::{parse, Parsed};
use vb6_syntax::frontend::ast::PrintItemKind::{Spc, Tab, Value};
use vb6_syntax::frontend::ast::PrintSeparator::{Comma, End, Semicolon};
use vb6_syntax::frontend::ast::{AstLit, ExprNode, FileIoKind, NodeId, PrintItemKind, PrintSeparator};

type Item = (PrintItemKind, Option<String>, PrintSeparator);

/// A name or Integer literal as written.
fn text(p: &Parsed, id: NodeId) -> String {
    match p.node(id) {
        ExprNode::NameRef { sym, .. } => p.name(*sym).to_string(),
        ExprNode::Literal { lit: AstLit::Int(n) } => n.to_string(),
        _ => panic!("unexpected operand"),
    }
}

/// The items of the only statement of the procedure, which must be a `kind`
/// statement on channel 1.
fn items(statement: &str, kind: FileIoKind) -> Vec<Item> {
    let p = parse(&format!("Sub S()\n{statement}\nEnd Sub\n"));
    assert_eq!(p.found, vec![], "{statement}");
    let body = p.proc_body(0);
    assert_eq!(body.len(), 1, "{statement}");
    let ExprNode::FileIoStmt { kind: found, channel: Some(channel), channel_marks, args, open_mode, open_flags } =
        p.node(body[0])
    else {
        panic!("not a file statement: {statement}")
    };
    assert_eq!((*found, text(&p, *channel), channel_marks.as_slice()), (kind, "1".to_string(), &[true][..]));
    assert_eq!((*open_mode, *open_flags), (0, 0));
    args.iter()
        .map(|&item| match p.node(item) {
            ExprNode::PrintItem { kind, value, separator } => (*kind, value.map(|v| text(&p, v)), *separator),
            _ => panic!("not an item"),
        })
        .collect()
}

fn item(kind: PrintItemKind, value: &str, separator: PrintSeparator) -> Item {
    (kind, (!value.is_empty()).then(|| value.to_string()), separator)
}

#[test]
fn every_separator_and_empty_entry() {
    let cases: &[(&str, Vec<Item>)] = &[
        ("Print #1,", vec![item(Value, "", End)]),
        ("Print #1, a", vec![item(Value, "a", End)]),
        ("Print #1, a;", vec![item(Value, "a", Semicolon), item(Value, "", End)]),
        ("Print #1, a,", vec![item(Value, "a", Comma), item(Value, "", End)]),
        ("Print #1, a x", vec![item(Value, "a", Semicolon), item(Value, "x", End)]),
        ("Print #1, ;", vec![item(Value, "", Semicolon), item(Value, "", End)]),
        ("Print #1, , a", vec![item(Value, "", Comma), item(Value, "a", End)]),
        ("Print #1, a: ", vec![item(Value, "a", End)]),
        ("Print #1, a ' note", vec![item(Value, "a", End)]),
    ];
    for (statement, expected) in cases {
        assert_eq!(&items(statement, FileIoKind::Print), expected, "{statement}");
    }
}

#[test]
fn spc_and_tab_entries() {
    let cases: &[(&str, Vec<Item>)] = &[
        ("Print #1, Spc(2)", vec![item(Spc, "2", End)]),
        ("Print #1, Spc(n); a", vec![item(Spc, "n", Semicolon), item(Value, "a", End)]),
        ("Print #1, Tab(5), a", vec![item(Tab, "5", Comma), item(Value, "a", End)]),
        ("Print #1, Tab; a", vec![item(Tab, "", Semicolon), item(Value, "a", End)]),
        ("Print #1, Tab", vec![item(Tab, "", End)]),
        ("Print #1, Tab(5) a", vec![item(Tab, "5", Semicolon), item(Value, "a", End)]),
        ("Print #1, a; Spc(3);", vec![item(Value, "a", Semicolon), item(Spc, "3", Semicolon), item(Value, "", End)]),
    ];
    for (statement, expected) in cases {
        assert_eq!(&items(statement, FileIoKind::Print), expected, "{statement}");
    }
}

#[test]
fn a_single_line_if_ends_the_list_at_else() {
    let p = parse("Sub S()\nIf q Then Print #1, a Else Print #1, x;\nEnd Sub\n");
    assert_eq!(p.found, vec![]);
    let body = p.proc_body(0);
    let ExprNode::If { then_body, else_body: Some(else_body), .. } = p.node(body[0]) else {
        panic!("not an If")
    };
    let separators = |block: NodeId| -> Vec<PrintSeparator> {
        let statements = p.block(block);
        assert_eq!(statements.len(), 1);
        let ExprNode::FileIoStmt { args, .. } = p.node(statements[0]) else { panic!("not a Print") };
        args.iter()
            .map(|&a| match p.node(a) {
                ExprNode::PrintItem { separator, .. } => *separator,
                _ => panic!("not an item"),
            })
            .collect()
    };
    assert_eq!(separators(*then_body), vec![End]);
    assert_eq!(separators(*else_body), vec![Semicolon, End]);
}

#[test]
fn write_uses_the_same_items() {
    assert_eq!(
        items("Write #1, a, Tab(3); x;", FileIoKind::Write),
        vec![item(Value, "a", Comma), item(Tab, "3", Semicolon), item(Value, "x", Semicolon), item(Value, "", End)],
    );
}
