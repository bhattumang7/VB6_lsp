//! A value declared with an enumeration's name is a `Long` in every respect:
//! how it is stored, passed, converted and combined.

use std::borrow::Cow;

use vb6_sema::sema::{BoundModule, VbaType};

use super::project::{named_type, NamedType};

/// `module` with `Long` wherever it declares or types something by the name of
/// an enumeration.
pub(super) fn as_long<'m>(
    module: &'m BoundModule,
    project: &[Option<&BoundModule>],
) -> Cow<'m, BoundModule> {
    let mut rewritten = Cow::Borrowed(module);
    if !declares_enumeration_values(module, project) {
        return rewritten;
    }
    let is_enum = |sym| matches!(named_type(module, project, sym), Ok(NamedType::Enum));
    let owned = rewritten.to_mut();
    let procs = owned.procs.iter_mut().flat_map(|proc| {
        std::iter::once(&mut proc.ret_type)
            .chain(proc.params.iter_mut().map(|param| &mut param.vba_type))
            .chain(proc.locals.iter_mut().map(|local| &mut local.vba_type))
    });
    let declared = procs
        .chain(owned.module_vars.iter_mut().map(|var| &mut var.vba_type))
        .chain(
            owned
                .type_decls
                .iter_mut()
                .flat_map(|decl| decl.members.iter_mut().map(|member| &mut member.vba_type)),
        )
        .chain(owned.types.values_mut());
    for ty in declared {
        replace(ty, &is_enum);
    }
    rewritten
}

fn declares_enumeration_values(module: &BoundModule, project: &[Option<&BoundModule>]) -> bool {
    let procs = module.procs.iter().flat_map(|proc| {
        std::iter::once(&proc.ret_type)
            .chain(proc.params.iter().map(|param| &param.vba_type))
            .chain(proc.locals.iter().map(|local| &local.vba_type))
    });
    procs
        .chain(module.module_vars.iter().map(|var| &var.vba_type))
        .chain(
            module
                .type_decls
                .iter()
                .flat_map(|decl| decl.members.iter().map(|member| &member.vba_type)),
        )
        .chain(module.types.values())
        .any(|ty| named_by_enumeration(module, project, ty))
}

fn named_by_enumeration(
    module: &BoundModule,
    project: &[Option<&BoundModule>],
    ty: &VbaType,
) -> bool {
    match ty {
        VbaType::Array(element) => named_by_enumeration(module, project, element),
        // A name that stands for a class is none of these.
        VbaType::UserDefined(sym) => {
            !module.class_field_info.contains_key(sym)
                && matches!(named_type(module, project, *sym), Ok(NamedType::Enum))
        }
        _ => false,
    }
}

fn replace(ty: &mut VbaType, is_enum: &impl Fn(u32) -> bool) {
    match ty {
        VbaType::Array(element) => replace(element, is_enum),
        VbaType::UserDefined(sym) if is_enum(*sym) => *ty = VbaType::Long,
        _ => {}
    }
}
