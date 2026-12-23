//! Every expression says which text it was read from.

use vb6_syntax::frontend::ast::{ExprArena, ExprNode, NodeId};
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::ScannerContext;

/// The text marked for the target and the value of the assignment `line`.
fn marked(line: &str) -> (String, String) {
    let src = format!("Sub S()\n    {line}\nEnd Sub\n");
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::with_module_kind(&mut ctx, src.as_bytes(), ModuleKind::Standard);
    parser.parse_module(&mut arena);
    assert!(!parser.diagnostics.has_errors(), "{line}");
    let spans = std::mem::take(&mut parser.node_spans);
    let text = |id: NodeId| {
        let span = spans.get(id);
        src[span.start as usize..(span.start + span.len) as usize].to_string()
    };
    (0..arena.len() as u32)
        .find_map(|i| match arena.get(NodeId(i)) {
            ExprNode::Assign { target, value } => Some((text(*target), text(*value))),
            _ => None,
        })
        .expect(line)
}

#[test]
fn a_value_is_marked_from_its_first_word_to_its_last() {
    for value in [
        "5", "\"a b\"", "#1/2/2000#", "True", "Nothing", "x", "-x", "Not x", "x + 1", "x + y * 2", "(x)", "(x + 1) * 2",
        "f(1)", "f(1, 2)(3)", "o.p(1)", "o.p(1).q(2)", "o!k(1)", "Len(\"a\")", "TypeOf o Is T", "New T",
    ] {
        assert_eq!(marked(&format!("v = {value}")), ("v".to_string(), value.to_string()));
        assert_eq!(marked(&format!("v = {value} ' note")).1, value);
        assert_eq!(marked(&format!("v = {value}: w = 1")).1, value);
    }
    assert_eq!(marked("v = x + _\n  1").1, "x + _\n  1");
}

#[test]
fn a_member_is_marked_at_its_own_name() {
    assert_eq!(marked("o.p = o.q.r"), ("p".to_string(), "r".to_string()));
}

#[test]
fn an_indexed_target_is_marked_whole() {
    for target in ["a(1)", "a(1, 2)", "o.p(1)", "o.p(1)(2)", "Me.p(1)"] {
        assert_eq!(marked(&format!("{target} = 1")).0, target);
    }
    assert_eq!(marked("With o: .p(1) = 1: End With").0, ".p(1)");
}
