//! What a project shows to other programs.

use vb6_compile::{attribute_flag, attribute_number};
use vb6_sema::frontend::ast::{AstLit, ExprArena, ExprNode, NodeId};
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

/// What a class's attributes say to document it.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(super) struct ClassHelp {
    /// The last `VB_Description`, `None` without one or when it is empty.
    pub description: Option<String>,
    /// The last `VB_HelpID`, zero without one.
    pub help_context: u32,
}

/// The documentation a class module's attributes give it.
pub(super) fn class_help(context: &ScannerContext, arena: &ExprArena, top: &[NodeId]) -> ClassHelp {
    let mut help = ClassHelp::default();
    for_each_attribute(context, arena, top, |name, value| {
        if name.eq_ignore_ascii_case("VB_Description") {
            if let ExprNode::Literal { lit: AstLit::Str(text) } = arena.get(value) {
                help.description = Some(text.to_string()).filter(|text| !text.is_empty());
            }
        } else if name.eq_ignore_ascii_case("VB_HelpID") {
            if let Some(number) = attribute_number(arena, value) {
                help.help_context = number as u32;
            }
        }
    });
    help
}

/// Visits each module attribute that has one value, in source order.
fn for_each_attribute(
    context: &ScannerContext,
    arena: &ExprArena,
    top: &[NodeId],
    mut visit: impl FnMut(&str, NodeId),
) {
    let mut nodes: Vec<NodeId> = top.iter().rev().copied().collect();
    while let Some(node) = nodes.pop() {
        match arena.get(node) {
            ExprNode::Block { stmts } => nodes.extend(stmts.iter().rev().copied()),
            ExprNode::Attribute { target: None, name, values } => {
                if let [value] = values[..] {
                    visit(context.sym_name(*name as usize), value);
                }
            }
            _ => {}
        }
    }
}

/// What the last module attribute called `wanted` says, false without one.
fn last_flag(context: &ScannerContext, arena: &ExprArena, top: &[NodeId], wanted: &str) -> bool {
    let mut flag = false;
    for_each_attribute(context, arena, top, |name, value| {
        if name.eq_ignore_ascii_case(wanted) {
            flag = attribute_flag(arena, value).unwrap_or(flag);
        }
    });
    flag
}

#[cfg(test)]
#[path = "tests/public_items.rs"]
mod tests;
