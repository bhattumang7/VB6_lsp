//! Checks that need every use of a name in a procedure: the type-declaration character a use is
//! written with, and uses that come before the declaration.

use std::collections::{HashMap, HashSet};

use super::{Binder, ERR_DUPLICATE_DECLARATION, ERR_SUB_OR_FUNCTION_NOT_DEFINED, ERR_VARIABLE_NOT_DEFINED};
use crate::frontend::ast::{ExprNode, NodeId, ProcKind, Span};
use crate::frontend::token::TypeSuffix;
use crate::sema::project::Access;
use crate::sema::symbol::{BoundVar, NameResolution};
use crate::sema::types::VbaType;

/// "Type-declaration character does not match declared data type" (40102).
pub const ERR_TYPE_CHARACTER_MISMATCH: u16 = 40102;

/// A use of a name.
struct NameUse {
    sym: u32,
    suffix: TypeSuffix,
    span: Span,
    resolution: NameResolution,
    /// The name is called or indexed.
    called: bool,
}

/// The type a type-declaration character stands for.
fn suffix_type(suffix: TypeSuffix) -> Option<VbaType> {
    match suffix {
        TypeSuffix::None => None,
        TypeSuffix::Integer => Some(VbaType::Integer),
        TypeSuffix::Long => Some(VbaType::Long),
        TypeSuffix::Single => Some(VbaType::Single),
        TypeSuffix::Double => Some(VbaType::Double),
        TypeSuffix::String => Some(VbaType::String),
        TypeSuffix::Currency => Some(VbaType::Currency),
    }
}

/// The type of the elements of an array, or the type itself.
fn element_type(mut ty: &VbaType) -> &VbaType {
    while let VbaType::Array(element) = ty {
        ty = element;
    }
    ty
}

impl Binder<'_> {
    /// Runs the checks on the procedures and declarations of the module, once every name is
    /// resolved.
    pub(super) fn check_name_uses(&mut self) {
        let mut found: Vec<(u16, Span)> = Vec::new();
        let untyped = self.untyped_declarations();
        for use_ in self.uses_below(None) {
            self.check_type_character(&use_, &untyped, &mut found);
        }
        for proc_idx in 0..self.procs.len() {
            let body = self.procs[proc_idx].body;
            if body == u32::MAX {
                continue;
            }
            let uses = self.uses_below(Some(NodeId(body)));
            self.check_uses_before_declaration(proc_idx, &uses, &mut found);
            if !self.option_explicit {
                self.check_undeclared_type_characters(&uses, &mut found);
            }
        }
        found.sort_by_key(|(_, span)| span.start);
        for (code, span) in found {
            self.diagnostics.push(code as u32, span);
        }
    }

    /// The uses of names below `root`, or in the whole module, in the order of the text.
    fn uses_below(&self, root: Option<NodeId>) -> Vec<NameUse> {
        let nodes = match root {
            Some(root) => self.preorder_nodes(root),
            None => (0..self.arena.len() as u32).map(NodeId).collect(),
        };
        let mut called: HashSet<u32> = HashSet::new();
        for &node in &nodes {
            match self.arena.get(node) {
                ExprNode::Call { func, .. } => {
                    called.insert(func.0);
                }
                ExprNode::CallStmt { callee, .. } => {
                    called.insert(callee.0);
                }
                // A name alone is a call without arguments.
                ExprNode::Block { stmts } => called.extend(stmts.iter().map(|stmt| stmt.0)),
                _ => {}
            }
        }
        let mut uses: Vec<NameUse> = nodes
            .iter()
            .filter_map(|&node| {
                let ExprNode::NameRef { sym, suffix } = self.arena.get(node) else { return None };
                Some(NameUse {
                    sym: *sym,
                    suffix: *suffix,
                    span: self.spans.get(node),
                    resolution: self.resolutions.get(&node.0)?.clone(),
                    called: called.contains(&node.0),
                })
            })
            .collect();
        uses.sort_by_key(|use_| use_.span.start);
        uses
    }

    /// Where the names stand that are declared without a type: `Def` statements give them one.
    fn untyped_declarations(&self) -> HashSet<u32> {
        let mut untyped = HashSet::new();
        for index in 0..self.arena.len() as u32 {
            let node = NodeId(index);
            match self.arena.get(node) {
                ExprNode::DimItem { type_node: None, .. }
                | ExprNode::ReDimItem { type_node: None, .. }
                | ExprNode::ParamDef { type_node: None, .. }
                | ExprNode::ProcDecl { ret_type: None, .. }
                | ExprNode::DeclareDecl { ret_type: None, .. } => {
                    untyped.insert(self.spans.get(node).start);
                }
                _ => {}
            }
        }
        untyped
    }

    /// The type a name takes from its first letter.
    fn type_by_letter(&self, sym: u32) -> VbaType {
        let name = self.name_of(sym);
        name.chars().next().and_then(|letter| self.deftype_map.get(&letter)).cloned().unwrap_or_default()
    }

    /// A name used with a type-declaration character is declared with that type; an array, with
    /// elements of it.
    fn check_type_character(&self, use_: &NameUse, untyped: &HashSet<u32>, found: &mut Vec<(u16, Span)>) {
        let Some(written) = suffix_type(use_.suffix) else { return };
        if self.declared_type(use_, untyped).is_some_and(|declared| declared != Some(written)) {
            found.push((ERR_TYPE_CHARACTER_MISMATCH, use_.span));
        }
    }

    /// The type of the declaration a use names; `Some(None)` for a procedure that has no value,
    /// `None` when the use is not one this check judges.
    fn declared_type(&self, use_: &NameUse, untyped: &HashSet<u32>) -> Option<Option<VbaType>> {
        let given = |ty: &VbaType, at: Span| match element_type(ty) {
            VbaType::Variant if untyped.contains(&at.start) => self.type_by_letter(use_.sym),
            ty => ty.clone(),
        };
        let variable = |var: &BoundVar| {
            // The type of a constant declared without one is that of its value.
            let unknown = var.is_const && var.vba_type == VbaType::Variant && untyped.contains(&var.name_span.start);
            (!unknown).then(|| Some(given(&var.vba_type, var.name_span)))
        };
        match &use_.resolution {
            NameResolution::Local { proc_idx, local_idx: 0 } if self.returns_value(*proc_idx) => {
                self.result_type(*proc_idx, &given)
            }
            NameResolution::Local { proc_idx, local_idx } => variable(self.procs.get(*proc_idx)?.locals.get(*local_idx)?),
            NameResolution::Param { proc_idx, param_idx } => {
                let param = self.procs.get(*proc_idx)?.params.get(*param_idx)?;
                Some(Some(given(&param.vba_type, param.name_span)))
            }
            NameResolution::ModuleVar(index) => variable(self.module_vars.get(*index)?),
            NameResolution::Proc(index) => self.result_type(*index, &given),
            _ => None,
        }
    }

    fn returns_value(&self, proc_idx: usize) -> bool {
        self.procs.get(proc_idx).is_some_and(|proc| matches!(proc.kind, ProcKind::Function | ProcKind::PropGet))
    }

    /// The type of the result of a procedure of the module, as [`Self::declared_type`] gives it.
    fn result_type(&self, proc_idx: usize, given: &dyn Fn(&VbaType, Span) -> VbaType) -> Option<Option<VbaType>> {
        let proc = self.procs.get(proc_idx)?;
        match proc.kind {
            ProcKind::Sub => Some(None),
            ProcKind::Function | ProcKind::PropGet => match given(&proc.ret_type, proc.name_span) {
                VbaType::UserDefined(_) => None,
                ty => Some(Some(ty)),
            },
            ProcKind::PropLet | ProcKind::PropSet => None,
        }
    }

    /// A name that is used before it is declared in its procedure: the use already gave the name a
    /// meaning (a variable, or something declared outside), so the declaration is the second one.
    /// Where the use can have no meaning it is reported itself.
    fn check_uses_before_declaration(&self, proc_idx: usize, uses: &[NameUse], found: &mut Vec<(u16, Span)>) {
        let mut first_uses: HashMap<usize, &NameUse> = HashMap::new();
        for use_ in uses {
            if let NameResolution::Local { local_idx, .. } = use_.resolution {
                first_uses.entry(local_idx).or_insert(use_);
            }
        }
        let proc = &self.procs[proc_idx];
        for (local_idx, local) in proc.locals.iter().enumerate() {
            let Some(use_) = first_uses.get(&local_idx) else { continue };
            let name = self.name_of(local.sym_id);
            let is_parameter = proc.params.iter().any(|param| self.name_of(param.sym_id) == name);
            let is_result = local_idx == 0 && self.returns_value(proc_idx);
            if use_.span.start >= local.name_span.start || is_parameter || is_result {
                continue;
            }
            found.push(if self.has_meaning_outside(use_.sym) {
                (ERR_DUPLICATE_DECLARATION, local.name_span)
            } else if use_.called {
                (ERR_SUB_OR_FUNCTION_NOT_DEFINED, use_.span)
            } else if self.option_explicit {
                (ERR_VARIABLE_NOT_DEFINED, use_.span)
            } else {
                (ERR_DUPLICATE_DECLARATION, local.name_span)
            });
        }
    }

    /// Whether the name is declared outside the procedures of the module.
    fn has_meaning_outside(&self, sym: u32) -> bool {
        let resolution = match self.project {
            Some(_) => self.resolve_in_project(None, sym, Access::Get, false).0,
            None => self.resolve(None, sym),
        };
        resolution != NameResolution::Unresolved
    }

    /// A name that is not declared is a variable of the type its first use gives it. Later uses
    /// with another type-declaration character do not match it.
    fn check_undeclared_type_characters(&self, uses: &[NameUse], found: &mut Vec<(u16, Span)>) {
        let mut types: HashMap<String, VbaType> = HashMap::new();
        for use_ in uses {
            if use_.resolution != NameResolution::Unresolved || use_.called {
                continue;
            }
            let written = suffix_type(use_.suffix);
            let given = types
                .entry(self.name_of(use_.sym))
                .or_insert_with(|| written.clone().unwrap_or_else(|| self.type_by_letter(use_.sym)));
            if written.is_some_and(|written| written != *given) {
                found.push((ERR_TYPE_CHARACTER_MISMATCH, use_.span));
            }
        }
    }
}
