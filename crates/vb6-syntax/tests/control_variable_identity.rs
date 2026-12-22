//! Which variable a `For` and its `Next` name: a qualified name and a plain one can be the same.

mod common;
use common::{offset_of, parse, parse_kind};
use vb6_syntax::frontend::ast::ExprNode;
use vb6_syntax::frontend::parser::ModuleKind;

const WRONG_NEXT: u32 = 0x9ccd;
const IN_USE: u32 = 0x9cce;

/// A standard module `Module1` with a variable `i`, whose procedure has the lines `body`.
fn module(body: &str) -> String {
    format!("Attribute VB_Name = \"Module1\"\nPublic i As Long\nSub S()\n{body}\nEnd Sub\n")
}

#[test]
fn the_name_of_the_module_before_the_variable_changes_nothing() {
    for (control, next) in
        [("i", "Module1.i"), ("Module1.i", "i"), ("Module1.i", "Module1.i"), ("i", "Project1.Module1.i"), ("i", "module1.I")]
    {
        let p = parse(&module(&format!("For {control} = 1 To 2\nNext {next}")));
        assert_eq!(p.found, vec![], "{control} / {next}");
        let ExprNode::For { next_var: Some(var), .. } = p.node(p.proc_body(0)[0]) else { panic!("a For with its variable") };
        assert_eq!(matches!(p.node(*var), ExprNode::MemberAccess { .. }), next.contains('.'), "{next}");
    }
}

#[test]
fn a_local_variable_is_not_the_one_of_the_module() {
    let src = module("Dim i As Long\nFor i = 1 To 2\nNext Module1.i");
    assert_eq!(parse(&src).found, vec![(WRONG_NEXT, offset_of(&src, "Module1.i", 0), 7)]);
}

#[test]
fn a_member_of_a_variable_is_not_the_plain_name() {
    for declared in ["Dim r As T\n", "Dim Module1 As T\n"] {
        let owner = declared.split(' ').nth(1).unwrap();
        let src = module(&format!("{declared}For i = 1 To 2\nNext {owner}.i"));
        let at = offset_of(&src, "Next ", 0) + 5;
        assert_eq!(parse(&src).found, vec![(WRONG_NEXT, at, owner.len() as u32)], "{owner}");
    }
}

#[test]
fn an_object_module_is_no_owner_of_its_variables_by_name() {
    let src = module("For i = 1 To 2\nNext Module1.i");
    // Whether the name leads to the same variable is not for the text to say.
    assert_eq!(parse_kind(&src, ModuleKind::Class).found, vec![]);
}

#[test]
fn other_names_and_values_that_are_no_variable_are_wrong() {
    for next in ["Module1.j", "j", "i.j", "i(1)", "r!i", "i.f(1)!g"] {
        let src = module(&format!("For i = 1 To 2\nNext {next}"));
        let p = parse(&src);
        assert_eq!(p.found.iter().map(|d| (d.0, d.1)).collect::<Vec<_>>(), vec![(WRONG_NEXT, offset_of(&src, "Next ", 0) + 5)], "{next}");
    }
}

#[test]
fn members_and_elements_are_told_apart_by_their_names() {
    for (control, next, wrong) in [
        ("r.a", "r.a", false),
        ("r.a", "r.b", true),
        ("r.a", "a", true),
        ("a(1)", "a(1)", false),
        ("a(1)", "b(1)", true),
        ("r.a", "r!a", true),
    ] {
        let src = module(&format!("Dim r As T\nFor {control} = 1 To 2\nNext {next}"));
        let codes: Vec<u32> = parse(&src).found.iter().map(|d| d.0).collect();
        assert_eq!(codes, if wrong { vec![WRONG_NEXT] } else { vec![] }, "{control} / {next}");
    }
}

#[test]
fn members_of_the_with_object_are_no_plain_names() {
    let ok = parse(&module("With r\nFor .a = 1 To 2\nNext .a\nEnd With"));
    assert_eq!(ok.found, vec![]);
    let src = module("With r\nFor .i = 1 To 2\nNext i\nEnd With");
    assert_eq!(parse(&src).found, vec![(WRONG_NEXT, offset_of(&src, "Next i", 0) + 5, 1)]);
}

#[test]
fn a_variable_that_controls_an_enclosing_loop_is_in_use_however_it_is_written() {
    for (outer, inner) in [("i", "i"), ("i", "Module1.i"), ("Module1.i", "i"), ("a(1)", "a(2)"), ("r.a", "r.a")] {
        let src = module(&format!("Dim r As T\nFor {outer} = 1 To 2\nFor {inner} = 1 To 2\nNext\nNext"));
        let p = parse(&src);
        let at = src.rfind("For ").unwrap() as u32 + 4;
        assert_eq!(p.found.iter().map(|d| (d.0, d.1)).collect::<Vec<_>>(), vec![(IN_USE, at)], "{outer} / {inner}");
    }
}

#[test]
fn a_local_variable_leaves_the_one_of_the_module_free() {
    let p = parse(&module("Dim i As Long\nFor i = 1 To 2\nFor Module1.i = 1 To 2\nNext\nNext"));
    assert_eq!(p.found, vec![]);
}

#[test]
fn the_names_of_one_procedure_do_not_reach_the_next() {
    let src = "Attribute VB_Name = \"Module1\"\nPublic i As Long\nSub A()\nDim i As Long\nEnd Sub\nSub B()\nFor i = 1 To 2\nNext Module1.i\nEnd Sub\n";
    assert_eq!(parse(src).found, vec![]);
}
