//! The variables a public class declares, as its type library lists them.

use vb6_sema::frontend::ast::{ExprNode, NodeId};
use vb6_sema::sema::{bind, BoundModule};
use vb6_typelib::write::{Attributes, TypeDesc, VariableDeclaration, Visibility};

use crate::compile::{CompileError, ModuleSource, Unsupported};
use crate::public_variable::public_type;

/// The automation type of `Object`, which a public class cannot yet have `Public`.
const DISPATCH: u16 = 9;

/// The module variables of a public class, private ones included, in declaration order.
/// A variable of a type that is not implemented in a public class is refused, and so is any
/// variable in a module that has a `DefType` statement.
pub fn class_variable_declarations(
    source: &ModuleSource,
) -> Result<Vec<VariableDeclaration>, CompileError> {
    let bound =
        bind(source.context, source.arena, source.top, source.spans, source.visibility);
    if !bound.diagnostics.is_empty() {
        let diagnostics = bound.diagnostics.items().to_vec();
        return Err(CompileError::Binding { module: source.name.to_owned(), diagnostics });
    }
    declarations(source, &bound)
}

/// As [`class_variable_declarations`], for a module that is bound.
pub(crate) fn declarations(
    source: &ModuleSource,
    bound: &BoundModule,
) -> Result<Vec<VariableDeclaration>, CompileError> {
    // The types a `DefType` statement gives module variables are not implemented.
    if !bound.module_vars.is_empty() && has_def_type(source) {
        let module = source.name.to_owned();
        return Err(Unsupported::PublicClassDefType { module }.into());
    }
    bound
        .module_vars
        .iter()
        .map(|var| {
            let name = source.context.sym_name(var.sym_id as usize).to_owned();
            let simple = var.array_dims.is_none() && var.fixed_string_len.is_none() && !var.is_new;
            let automation = public_type(&var.vba_type)
                .filter(|_| simple)
                .map(|ty| ty.automation)
                .filter(|&automation| !(var.is_public && automation == DISPATCH));
            let Some(automation) = automation else {
                let module = source.name.to_owned();
                return Err(if var.is_public {
                    Unsupported::PublicClassVariable { module, name }
                } else {
                    Unsupported::PublicClassPrivateVariable { module, name }
                }
                .into());
            };
            Ok(VariableDeclaration {
                name,
                visibility: if var.is_public { Visibility::Public } else { Visibility::Private },
                ty: TypeDesc::Simple(automation),
                with_events: false,
                attributes: Attributes::default(),
            })
        })
        .collect()
}

fn has_def_type(source: &ModuleSource) -> bool {
    let mut nodes: Vec<NodeId> = source.top.to_vec();
    while let Some(node) = nodes.pop() {
        match source.arena.get(node) {
            ExprNode::Block { stmts } => nodes.extend(stmts.iter().copied()),
            ExprNode::DefType { .. } => return true,
            _ => {}
        }
    }
    false
}
