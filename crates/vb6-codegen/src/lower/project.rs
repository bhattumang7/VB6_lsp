//! What a resolved name declares: a variable or a procedure of this module or
//! of another standard module of the project.

use super::*;
use vb6_sema::sema::{BoundTypeDecl, ExternalDecl};

/// Where a module variable lives.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Home {
    /// In the data of the module being lowered.
    Own(usize),
    /// In the data of another standard module.
    Imported { module: usize, var: usize },
}

/// What a `VbaType::UserDefined` name that is not a class stands for.
pub(super) enum NamedType<'m> {
    Record { home: &'m BoundModule, decl: &'m BoundTypeDecl },
    Enum,
}

/// The record or enumeration `sym` names in `module`, its own or another
/// standard module's.
pub(super) fn named_type<'m>(
    module: &'m BoundModule,
    project: &[Option<&'m BoundModule>],
    sym: u32,
) -> Result<NamedType<'m>, LowerErrorKind> {
    match module.project_types.get(&sym) {
        // The two declarations one name stands for are not told apart.
        Some(None) => Err(LowerErrorKind::UnsupportedNode),
        Some(&Some((home, ExternalDecl::Type(index)))) => {
            let home = project.get(home).copied().flatten().ok_or(LowerErrorKind::Unresolved)?;
            let decl = home.type_decls.get(index).ok_or(LowerErrorKind::Unresolved)?;
            Ok(NamedType::Record { home, decl })
        }
        Some(&Some((_, ExternalDecl::Enum(_)))) => Ok(NamedType::Enum),
        _ => {
            if module.enum_decls.iter().any(|decl| decl.sym_id == sym) {
                return Ok(NamedType::Enum);
            }
            let decl = module.type_decls.iter().find(|decl| decl.sym_id == sym);
            let decl = decl.ok_or(LowerErrorKind::Unresolved)?;
            Ok(NamedType::Record { home: module, decl })
        }
    }
}

impl<'m> LowerCtx<'m> {
    /// Another standard module of the project.
    fn other_module(&self, module: usize) -> Option<&'m BoundModule> {
        self.project.get(module).copied().flatten()
    }

    fn is_own_module(&self, module: usize) -> bool {
        self.module_index == Some(module)
    }

    /// The module-level variable or constant a resolution names, if it names
    /// one.
    pub(super) fn module_variable(
        &self,
        resolution: &NameResolution,
    ) -> Option<(&'m BoundVar, Home)> {
        let own = |idx: usize| Some((self.module.module_vars.get(idx)?, Home::Own(idx)));
        match *resolution {
            NameResolution::ModuleVar(idx) => own(idx),
            NameResolution::External { module, decl: ExternalDecl::Var(var) } => {
                if self.is_own_module(module) {
                    return own(var);
                }
                let declared = self.other_module(module)?.module_vars.get(var)?;
                Some((declared, Home::Imported { module, var }))
            }
            _ => None,
        }
    }

    /// True when the resolution names a constant, which has a value and no
    /// storage.
    pub(super) fn is_constant(&self, resolution: &NameResolution) -> bool {
        match resolution {
            NameResolution::Local { local_idx, .. } => self.proc.locals[*local_idx].is_const,
            other => self.module_variable(other).is_some_and(|(var, _)| var.is_const),
        }
    }

    /// True when the expression is a variable written as a name, alone or
    /// qualified by its module or project.
    pub(super) fn is_variable_name(&self, expr_arena: &ExprArena, node: NodeId) -> bool {
        if self.module.resolutions.get(&node.0).is_some_and(|r| self.is_constant(r)) {
            return false;
        }
        match expr_arena.get(node) {
            ExprNode::NameRef { .. } => true,
            ExprNode::MemberAccess { .. } => self.names_module_variable(node),
            _ => false,
        }
    }

    pub(super) fn names_module_variable(&self, node: NodeId) -> bool {
        self.module.resolutions.get(&node.0).is_some_and(|r| self.module_variable(r).is_some())
    }

    /// The procedure a resolution names, if it names one of a standard module,
    /// with the constant-table entry that calls it.
    pub(super) fn procedure(
        &self,
        resolution: &NameResolution,
    ) -> Option<(&'m BoundProc, Constant)> {
        let own = |idx: usize| Some((self.module.procs.get(idx)?, Constant::Procedure(idx)));
        match *resolution {
            NameResolution::Proc(idx) => own(idx),
            NameResolution::External { module, decl: ExternalDecl::Proc(proc_idx) } => {
                if self.is_own_module(module) {
                    return own(proc_idx);
                }
                let declared = self.other_module(module)?.procs.get(proc_idx)?;
                Some((declared, Constant::ModuleProcedure { module, proc_idx }))
            }
            _ => None,
        }
    }
}

/// Whether the resolution names a procedure, of whichever module.
pub(super) fn names_procedure(resolution: Option<&NameResolution>) -> bool {
    matches!(
        resolution,
        Some(
            NameResolution::Proc(_)
                | NameResolution::External { decl: ExternalDecl::Proc(_), .. }
        )
    )
}
