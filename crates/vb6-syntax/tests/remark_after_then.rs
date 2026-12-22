//! A remark straight after `Then` leaves the single-line `If` open to the end of the procedure.

mod common;
use common::{offset_of, parse};
use vb6_syntax::frontend::ast::ExprNode;

const SYNTAX: u32 = 0x9c70;

#[test]
fn the_closing_line_of_the_procedure_is_reported() {
    for end in ["Sub", "Function"] {
        let src = format!("{end} S()\nIf x = 1 Then Rem c\ny = 2\nEnd {end}\n");
        let p = parse(&src);
        assert_eq!(p.found, vec![(SYNTAX, offset_of(&src, "End ", 0), 3)]);
        let body = p.proc_body(0);
        assert_eq!(body.len(), 1);
        let ExprNode::If { cond, then_body, else_body: None } = p.node(body[0]) else { panic!("an If without Else") };
        assert_eq!(common::show(&p, *cond), "(Eq x Int(1))");
        let inner = p.block(*then_body);
        assert_eq!(inner.iter().map(|n| common::show(&p, *n)).collect::<Vec<_>>(), vec!["(= y Int(2))"]);
    }
}

#[test]
fn nothing_closes_or_continues_it() {
    for (line, code) in [
        ("End If", END_IF),
        ("Else", ELSE),
        ("ElseIf y Then", ELSE),
        ("Next", NEXT),
        ("Loop", LOOP),
        ("Wend", WEND),
    ] {
        let src = format!("Sub S()\nIf x = 1 Then Rem c\n{line}\nEnd Sub\n");
        let p = parse(&src);
        let at = offset_of(&src, &format!("\n{line}"), 0) + 1;
        assert_eq!((p.found[0].0, p.found[0].1), (code, at), "{line}");
        assert_eq!(p.found.len(), 2, "{line}: {:?}", p.found);
        assert_eq!((p.found[1].0, p.found[1].1), (SYNTAX, src.rfind("End Sub").unwrap() as u32), "{line}");
    }
}

const END_IF: u32 = 0x9c97;
const ELSE: u32 = 0x9c96;
const NEXT: u32 = 0x9c98;
const LOOP: u32 = 0x9c99;
const WEND: u32 = 0x9c9a;

#[test]
fn it_may_stand_inside_another_single_line_if() {
    let src = "Sub S()\nIf x Then If y Then Rem c\nz = 1\nEnd Sub\nSub T()\nEnd Sub\n";
    let p = parse(src);
    assert_eq!(p.found, vec![(SYNTAX, offset_of(src, "End Sub", 0), 3)]);
    let ExprNode::If { then_body, .. } = p.node(p.proc_body(0)[0]) else { panic!("an If") };
    let ExprNode::If { then_body, .. } = p.node(p.block(*then_body)[0]) else { panic!("an If") };
    assert_eq!(common::show(&p, p.block(*then_body)[0]), "(= z Int(1))");
}

#[test]
fn a_comment_mark_after_then_opens_a_block() {
    assert_eq!(parse("Sub S()\nIf x = 1 Then ' c\ny = 2\nEnd If\nEnd Sub\n").found, vec![]);
}
