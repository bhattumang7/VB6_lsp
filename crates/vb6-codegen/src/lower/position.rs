//! The source position an error is reported at.

use vb6_sema::frontend::ast::{ExprArena, ExprNode, NodeId, NodeSpans, Span};

/// `span`, unless none was recorded.
pub(super) fn recorded(span: Span) -> Option<Span> {
    (span != Span::DUMMY).then_some(span)
}

/// The first recorded token of an expression, or of the line that starts a
/// statement: the statements inside a block statement are on other lines.
pub(super) fn first_token(id: NodeId, arena: &ExprArena, spans: &NodeSpans) -> Option<Span> {
    if let Some(span) = recorded(spans.get(id)) {
        return Some(span);
    }
    let header: Vec<NodeId> = match arena.get(id) {
        ExprNode::If { cond, .. } | ExprNode::While { cond, .. } => vec![*cond],
        ExprNode::Do { cond, .. } => cond.iter().copied().collect(),
        ExprNode::For { var, start, end, step, .. } => {
            [Some(*var), Some(*start), Some(*end), *step].into_iter().flatten().collect()
        }
        ExprNode::ForEach { var, collection, .. } => vec![*var, *collection],
        ExprNode::With { obj, .. } => vec![*obj],
        ExprNode::SelectCase { subject, .. } => vec![*subject],
        ExprNode::Block { .. } | ExprNode::CaseBlock { .. } | ExprNode::CaseElse { .. } => {
            Vec::new()
        }
        node => {
            let mut children = Vec::new();
            node.for_each_child(&mut |child| children.push(child));
            children
        }
    };
    header
        .into_iter()
        .filter_map(|child| first_token(child, arena, spans))
        .min_by_key(|span| span.start)
}
