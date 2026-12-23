//! What a resolved name declares: a variable or a procedure of this module or
//! of another standard module of the project.

use super::*;
use super::expr::unparenthesized;
use vb6_sema::sema::{BoundTypeDecl, ConstantValue, ExternalDecl};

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

    /// The member of an enumeration that a resolution names, with the module
    /// declaring it when that is another one.
    pub(super) fn enum_member(
        &self,
        resolution: &NameResolution,
    ) -> Option<(Option<&'m BoundModule>, usize, usize)> {
        match *resolution {
            NameResolution::EnumMember { enum_idx, member_idx } => {
                Some((None, enum_idx, member_idx))
            }
            NameResolution::External {
                module,
                decl: ExternalDecl::EnumMember { enum_idx, member_idx },
            } => {
                let other = match self.is_own_module(module) {
                    true => None,
                    false => Some(self.other_module(module)?),
                };
                Some((other, enum_idx, member_idx))
            }
            _ => None,
        }
    }

    /// The `Long` value of the enumeration member named at `node`. A name that
    /// is not qualified by its enumeration must belong to only one: of the
    /// module declaring it, and for another module's, of all other modules.
    pub(super) fn enum_value(
        &self,
        node: NodeId,
        qualifier: Option<NodeId>,
    ) -> Option<Result<i32, LowerErrorKind>> {
        let resolution = self.module.resolutions.get(&node.0)?;
        let (home, enum_idx, member_idx) = self.enum_member(resolution)?;
        let declaring = home.unwrap_or(self.module);
        let member = declaring.enum_decls.get(enum_idx)?.members.get(member_idx)?;
        let by_enumeration = qualifier.is_some_and(|q| {
            matches!(
                self.module.resolutions.get(&q.0),
                Some(NameResolution::External { decl: ExternalDecl::Enum(_), .. })
            )
        });
        let named_in = |module: &BoundModule, public_only: bool| {
            module
                .enum_decls
                .iter()
                .filter(|decl| !public_only || decl.is_public)
                .filter(|decl| {
                    decl.members.iter().any(|m| m.name.eq_ignore_ascii_case(&member.name))
                })
                .count()
        };
        let ambiguous = !by_enumeration
            && match (home, qualifier) {
                (None, _) => named_in(self.module, false) > 1,
                // Qualified by its module: that module alone is searched.
                (Some(other), Some(_)) => named_in(other, true) > 1,
                (Some(_), None) => {
                    let others = self.project.iter().enumerate();
                    others
                        .filter(|&(index, _)| !self.is_own_module(index))
                        .filter_map(|(_, module)| *module)
                        .map(|module| named_in(module, true))
                        .sum::<usize>()
                        > 1
                }
            };
        Some(match member.value {
            _ if ambiguous => Err(LowerErrorKind::AmbiguousName),
            Some(value) => Ok(value),
            None => Err(LowerErrorKind::Unresolved),
        })
    }

    /// True when the resolution names a constant, which has a value and no
    /// storage.
    pub(super) fn is_constant(&self, resolution: &NameResolution) -> bool {
        match resolution {
            NameResolution::Local { local_idx, .. } => self.proc.locals[*local_idx].is_const,
            other => {
                self.enum_member(other).is_some()
                    || self.module_variable(other).is_some_and(|(var, _)| var.is_const)
            }
        }
    }

    /// True when the expression is a name that stands for a constant, declared
    /// here or elsewhere.
    pub(super) fn is_constant_node(&self, node: NodeId) -> bool {
        self.module.outside_constants.contains_key(&node.0)
            || self.module.resolutions.get(&node.0).is_some_and(|r| self.is_constant(r))
    }

    /// True when the expression names the constant that is no string at all.
    pub(super) fn is_null_string(&self, node: NodeId) -> bool {
        self.module
            .outside_constants
            .get(&node.0)
            .is_some_and(|c| c.value == ConstantValue::NoString)
    }

    /// Note that a call has taken the argument `node` as a `String`.
    pub(super) fn accept_null_string(&self, node: NodeId) {
        if self.is_null_string(node) {
            self.accepted_null_strings.borrow_mut().insert(node);
        }
    }

    /// The first use under `root`, in source order, of no string at all as
    /// something other than a `String`, or in a place where that is not
    /// implemented. It is implemented as the value assigned to a `String`, as
    /// an operand joined or compared with a `String`, and as the argument of a
    /// `String` parameter.
    pub(super) fn unaccepted_null_string(
        &self,
        root: NodeId,
        expr_arena: &ExprArena,
    ) -> Option<NodeId> {
        let string = |id: &NodeId| self.module.types.get(&id.0) == Some(&VbaType::String);
        let mut stack = vec![root];
        while let Some(id) = stack.pop() {
            let accept = |operand: NodeId| {
                self.accept_null_string(unparenthesized(operand, expr_arena));
            };
            match expr_arena.get(id) {
                ExprNode::Assign { target, value } if string(target) => accept(*value),
                ExprNode::BinOp { lhs, rhs, .. } if string(lhs) && string(rhs) => {
                    accept(*lhs);
                    accept(*rhs);
                }
                _ => {}
            }
            if self.is_null_string(id) && !self.accepted_null_strings.borrow().contains(&id) {
                return Some(id);
            }
            let first_child = stack.len();
            expr_arena.get(id).for_each_child(&mut |child| stack.push(child));
            stack[first_child..].reverse();
        }
        None
    }

    /// True when the expression is a variable written as a name, alone or
    /// qualified by its module or project.
    pub(super) fn is_variable_name(&self, expr_arena: &ExprArena, node: NodeId) -> bool {
        if self.is_constant_node(node) {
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
