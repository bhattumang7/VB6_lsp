//! The variables a public class declares, as its type library lists them.

use vb6_sema::frontend::ast::{ExprNode, NodeId};
use vb6_sema::sema::{bind, BoundModule, BoundVar, VbaType};
use vb6_typelib::write::{
    Attributes, ClassDeclarations, NamedType, TypeDesc, VariableDeclaration, Visibility,
};

use crate::class_method::procedure_declaration;
use crate::class_procedures::ClassMethods;

use crate::compile::{CompileError, ModuleSource, Unsupported};
use crate::public_variable::public_type;

/// The automation type of a `String`, of a fixed length or not.
const BSTR: u16 = 8;

/// The module variables of a public class, private ones included, in declaration order.
/// A variable of a type that is not implemented in a public class is refused, and so is any
/// variable in a module that has a `DefType` statement. Arrays and fixed-length strings can
/// only be `Private`.
pub fn class_variable_declarations(
    source: &ModuleSource,
) -> Result<Vec<VariableDeclaration>, CompileError> {
    declarations(source, &bound_module(source)?)
}

/// The variables, as [`class_variable_declarations`] lists them, and the procedures a public
/// class declares, private ones included, each in declaration order. `qualified` says that a
/// procedure is written `Friend` or `Static`, which is refused, as is any procedure that is
/// not implemented in a class.
pub fn class_member_declarations(
    source: &ModuleSource,
    qualified: bool,
) -> Result<ClassDeclarations, CompileError> {
    let bound = bound_module(source)?;
    let variables = declarations(source, &bound)?;
    let methods = ClassMethods::of(source, &bound, qualified)?;
    let procedures = methods.subs.iter().map(procedure_declaration).collect();
    Ok(ClassDeclarations { variables, procedures, events: Vec::new() })
}

fn bound_module(source: &ModuleSource) -> Result<BoundModule, CompileError> {
    let bound =
        bind(source.context, source.arena, source.top, source.spans, source.visibility);
    if !bound.diagnostics.is_empty() {
        let diagnostics = bound.diagnostics.items().to_vec();
        return Err(CompileError::Binding { module: source.name.to_owned(), diagnostics });
    }
    Ok(bound)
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
            let Some(ty) = description(var) else {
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
                ty,
                with_events: false,
                attributes: Attributes::default(),
            })
        })
        .collect()
}

/// `None` for a variable a public class cannot yet declare.
fn description(var: &BoundVar) -> Option<TypeDesc<NamedType>> {
    if var.is_new {
        return None;
    }
    let (element, is_array) = match &var.vba_type {
        VbaType::Array(element) => (element.as_ref(), true),
        other => (other, false),
    };
    let automation = public_type(element)?.automation;
    let fixed_string = var.fixed_string_len.is_some();
    if var.is_public && (is_array || fixed_string) {
        return None;
    }
    let element = TypeDesc::Simple(if fixed_string { BSTR } else { automation });
    Some(if is_array { TypeDesc::SafeArray(Box::new(element)) } else { element })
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
