//! What a public class declares, as its type library lists it.

use vb6_sema::frontend::ast::{ExprNode, NodeId};
use vb6_sema::sema::{bind, BoundModule, BoundVar, VbaType};
use vb6_typelib::write::{
    ProcedureKind,
    Attributes, ClassDeclarations, NamedType, ProcedureDeclaration, TypeDesc, UserType,
    UserTypeBody, VariableDeclaration, Visibility,
};

use crate::class_method::procedure_declaration;
use crate::class_procedures::ClassMethods;

use crate::compile::{CompileError, ModuleSource, Unsupported};
use crate::member_type::{member_type, own_names, TypeNames};

/// The automation type of a `String`, of a fixed length or not.
const BSTR: u16 = 8;

/// The module variables of a public class, private ones included, in declaration order.
/// A variable of a type that is not implemented in a public class is refused, and so is any
/// variable in a module that has a `DefType` statement. Arrays and fixed-length strings can
/// only be `Private`.
pub fn class_variable_declarations(
    source: &ModuleSource,
) -> Result<Vec<VariableDeclaration>, CompileError> {
    let bound = bound_module(source)?;
    let names = own_names(source, &bound);
    let result = declarations(source, &bound, &names);
    drop(names);
    result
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
    let names = own_names(source, &bound);
    let variables = declarations(source, &bound, &names)?;
    let methods = ClassMethods::of(source, &bound, qualified, &names)?;
    let procedures: Vec<_> = methods.subs.iter().map(procedure_declaration).collect();
    refuse_private_enums(source, &bound, &variables, &procedures)?;
    Ok(ClassDeclarations { variables, procedures, events: Vec::new() })
}

/// The `Public Enum`s of a public class, in declaration order. A `Public Type` is refused, as
/// is a member whose value is not known.
pub fn class_enum_types(source: &ModuleSource) -> Result<Vec<UserType>, CompileError> {
    let bound = bound_module(source)?;
    let refused = || {
        let module = source.name.to_owned();
        CompileError::from(Unsupported::ClassMember { module })
    };
    if bound.type_decls.iter().any(|record| record.is_public) {
        return Err(refused());
    }
    bound
        .enum_decls
        .iter()
        .filter(|declared| declared.is_public)
        .map(|declared| {
            let members = declared
                .members
                .iter()
                .map(|member| {
                    let name = source.context.sym_name(member.sym_id as usize).to_owned();
                    Some((name, member.value?))
                })
                .collect::<Option<Vec<_>>>()
                .ok_or_else(refused)?;
            Ok(UserType {
                name: source.context.sym_name(declared.sym_id as usize).to_owned(),
                id: None,
                body: UserTypeBody::Enum(members),
            })
        })
        .collect()
}

/// A `Private Enum` cannot be the type of what other programs see.
fn refuse_private_enums(
    source: &ModuleSource,
    bound: &BoundModule,
    variables: &[VariableDeclaration],
    procedures: &[ProcedureDeclaration],
) -> Result<(), CompileError> {
    let private: Vec<&str> = bound
        .enum_decls
        .iter()
        .filter(|declared| !declared.is_public)
        .map(|declared| source.context.sym_name(declared.sym_id as usize))
        .collect();
    let is_private = |ty: &TypeDesc<NamedType>| {
        let ty = match ty {
            TypeDesc::SafeArray(element) => element,
            ty => ty,
        };
        matches!(ty, TypeDesc::Named(NamedType::Enum(name)) if private.contains(&name.as_str()))
    };
    let variables = variables
        .iter()
        .filter(|variable| variable.visibility == Visibility::Public)
        .map(|variable| &variable.ty);
    let procedures =
        procedures.iter().filter(|procedure| procedure.visibility == Visibility::Public);
    let used = procedures.flat_map(|procedure| {
        let result = match &procedure.kind {
            ProcedureKind::Function(ty) | ProcedureKind::PropertyGet(ty) => Some(ty),
            _ => None,
        };
        procedure.params.iter().map(|parameter| &parameter.ty).chain(result)
    });
    if variables.chain(used).any(is_private) {
        let module = source.name.to_owned();
        return Err(Unsupported::ClassMember { module }.into());
    }
    Ok(())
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
    names: &TypeNames,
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
            let Some(ty) = description(var, names) else {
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
fn description(var: &BoundVar, names: &TypeNames) -> Option<TypeDesc<NamedType>> {
    if var.is_new {
        return None;
    }
    let (element, is_array) = match &var.vba_type {
        VbaType::Array(element) => (element.as_ref(), true),
        other => (other, false),
    };
    let (ty, named) = member_type(element, names)?;
    // Arrays of a class, and private variables of one, are not implemented.
    if matches!(named, Some(NamedType::Class(_))) && (is_array || !var.is_public) {
        return None;
    }
    let fixed_string = var.fixed_string_len.is_some();
    if var.is_public && (is_array || fixed_string) {
        return None;
    }
    let element = match named {
        // Only what other programs see is described by its name.
        Some(named) if var.is_public => TypeDesc::Named(named),
        _ => TypeDesc::Simple(if fixed_string { BSTR } else { ty.automation }),
    };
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
