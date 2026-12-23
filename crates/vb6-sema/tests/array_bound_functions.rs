//! `UBound` and `LBound` are `Long`, whatever the array and the dimension.

use vb6_sema::sema::{bind, VbaType};
use vb6_syntax::frontend::ast::{ExprArena, ExprNode, NodeId};
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::ScannerContext;

#[test]
fn a_bound_of_an_array_is_a_long() {
    for call in ["UBound(a)", "LBound(a)", "UBound(a, 2)", "LBound(a, 2)", "ubound(a)"] {
        let source = format!("Sub S()\n    Dim a() As String\n    x = {call}\nEnd Sub\n");
        let mut context = ScannerContext::new(1, 1, 0x0409);
        context.intern_keywords();
        let mut arena = ExprArena::new();
        let mut parser =
            Parser::with_module_kind(&mut context, source.as_bytes(), ModuleKind::Standard);
        let top = parser.parse_module(&mut arena);
        let spans = std::mem::take(&mut parser.node_spans);
        let visibility = std::mem::take(&mut parser.decl_public);
        drop(parser);
        let module = bind(&context, &arena, &top, &spans, &visibility);
        let calls: Vec<_> = module
            .types
            .iter()
            .filter(|(id, _)| matches!(arena.get(NodeId(**id)), ExprNode::Call { .. }))
            .map(|(_, ty)| ty.clone())
            .collect();
        assert_eq!(calls, [VbaType::Long], "{call}");
    }
}
