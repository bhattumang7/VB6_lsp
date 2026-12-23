//! What a project shows to other programs.

use vb6_compile::attribute_flag;
use vb6_sema::frontend::ast::{ExprArena, ExprNode, NodeId};
use vb6_sema::frontend::scanner::ScannerContext;

/// Whether a class module's attributes make it public: what its last `VB_Exposed` says,
/// false without one.
pub(super) fn is_public_class(context: &ScannerContext, arena: &ExprArena, top: &[NodeId]) -> bool {
    last_flag(context, arena, top, "VB_Exposed")
}

/// Whether a class module's attributes let other programs create it: what its last
/// `VB_Creatable` says, false without one.
pub(super) fn is_creatable_class(context: &ScannerContext, arena: &ExprArena, top: &[NodeId]) -> bool {
    last_flag(context, arena, top, "VB_Creatable")
}

/// What the last module attribute called `wanted` says, false without one.
fn last_flag(context: &ScannerContext, arena: &ExprArena, top: &[NodeId], wanted: &str) -> bool {
    let mut flag = false;
    let mut nodes: Vec<NodeId> = top.iter().rev().copied().collect();
    while let Some(node) = nodes.pop() {
        match arena.get(node) {
            ExprNode::Block { stmts } => nodes.extend(stmts.iter().rev().copied()),
            ExprNode::Attribute { target: None, name, values } => {
                let name = context.sym_name(*name as usize);
                if let [value] = values[..] {
                    if name.eq_ignore_ascii_case(wanted) {
                        flag = attribute_flag(arena, value).unwrap_or(flag);
                    }
                }
            }
            _ => {}
        }
    }
    flag
}

#[cfg(test)]
#[path = "tests/public_items.rs"]
mod tests;
