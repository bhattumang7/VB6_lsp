//! What the attributes of a class module say, and what a class may declare.

use vb6_sema::frontend::ast::{ExprNode, NodeId};

use crate::compile::{attribute_flag, CompileError, ModuleSource, Unsupported};

/// What a class's attributes say of it. Without an attribute the answer is no.
#[derive(Debug, Clone, Copy, Default)]
pub(crate) struct ClassAttributes {
    /// The last `VB_Creatable`.
    pub creatable: bool,
    /// The last `VB_Exposed`: the class is public.
    pub public: bool,
}

/// Refuses a class module that has an attribute or a declaration that is not implemented for
/// it. A private class may declare variables. A public one, which only an in-process server
/// (`in_process`) may hold, declares nothing.
pub(crate) fn check_class(
    source: &ModuleSource,
    in_process: bool,
) -> Result<ClassAttributes, CompileError> {
    let module = || source.name.to_owned();
    let mut attributes = ClassAttributes::default();
    let mut declares = false;
    let mut nodes: Vec<NodeId> = source.top.iter().rev().copied().collect();
    while let Some(node) = nodes.pop() {
        match source.arena.get(node) {
            ExprNode::Block { stmts } => nodes.extend(stmts.iter().rev().copied()),
            ExprNode::DimItem { is_const: false, with_events: false, .. } => declares = true,
            ExprNode::OptionExplicit
            | ExprNode::OptionBase { .. }
            | ExprNode::OptionCompare { .. }
            | ExprNode::DefType { .. } => {}
            ExprNode::Attribute { target: None, name, values } => {
                let name = source.context.sym_name(*name as usize);
                if !read_attribute(&mut attributes, source, name, values, in_process) {
                    let (module, attribute) = (module(), name.to_owned());
                    return Err(Unsupported::ClassAttribute { module, attribute }.into());
                }
            }
            _ => return Err(Unsupported::ClassMember { module: module() }.into()),
        }
    }
    if attributes.public && declares {
        return Err(Unsupported::ClassMember { module: module() }.into());
    }
    Ok(attributes)
}

/// Records what one attribute says. Returns false for an attribute or a value that is not
/// implemented.
fn read_attribute(
    attributes: &mut ClassAttributes,
    source: &ModuleSource,
    name: &str,
    values: &[NodeId],
    in_process: bool,
) -> bool {
    let name = name.to_ascii_lowercase();
    if name == "vb_name" {
        return true;
    }
    let [value] = values else { return false };
    let Some(value) = attribute_flag(source.arena, *value) else { return false };
    match name.as_str() {
        "vb_creatable" => attributes.creatable = value,
        "vb_exposed" if in_process || !value => attributes.public = value,
        "vb_globalnamespace" | "vb_predeclaredid" => return !value,
        _ => return false,
    }
    true
}
