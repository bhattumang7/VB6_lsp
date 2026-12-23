//! What may stand where a statement stores a value.
//!
//! `For`, `For Each`, `Input #`, `Line Input #` and `Get` store into a variable, and `Len` measures
//! one: a constant, the value of an expression and the result of a function or property are not
//! variables. An assignment may also not name a whole array or the result of a function.

use super::Binder;
use crate::frontend::ast::{ExprNode, FileIoKind, NodeId, ProcKind, Span};
use crate::sema::project::{Arity, SemType};
use crate::sema::symbol::{ExternalDecl, NameResolution};
use crate::sema::types::VbaType;

/// "Can't assign to array" (40093).
pub const ERR_ASSIGNMENT_TO_ARRAY: u16 = 40093;
/// "Variable required - can't assign to this expression" (40120).
pub const ERR_VARIABLE_REQUIRED: u16 = 40120;
/// "Function call on left-hand side of assignment must return Variant or Object" (40148).
pub const ERR_ASSIGNMENT_TO_FUNCTION: u16 = 40148;

/// What an expression stands for.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Place {
    /// A variable, an element of an array, or a field of a record.
    Variable,
    /// An element of the array a Variant holds: a variable, but not one a loop can count with.
    VariantElement,
    /// A value that is not stored in a variable.
    Value,
    /// Not known, or an expression that has another error.
    Unknown,
}

impl Binder<'_> {
    /// The operand of a statement that stores into a variable, and nothing else: names in it are
    /// not reported as assignments to constants or read-only properties.
    pub(super) fn stores_into_variable(&self, statement: NodeId) -> bool {
        matches!(
            self.arena.get(statement),
            ExprNode::For { .. }
                | ExprNode::ForEach { .. }
                | ExprNode::FileIoStmt { kind: FileIoKind::Input | FileIoKind::LineInput | FileIoKind::Get, .. }
        )
    }

    /// Whether a name stands before the declaration of the local it was resolved to; that
    /// declaration is then the error.
    pub(super) fn used_before_declared(&self, node: NodeId, resolution: &NameResolution) -> bool {
        let NameResolution::Local { proc_idx, local_idx } = resolution else { return false };
        self.procs
            .get(*proc_idx)
            .and_then(|proc| proc.locals.get(*local_idx))
            .is_some_and(|local| self.spans.get(node).start < local.name_span.start)
    }

    /// Whether a `For Each` counts with something that is not a variable.
    pub(super) fn needs_a_variable(&self, var: NodeId) -> bool {
        matches!(self.place(var), Place::Value | Place::VariantElement)
    }

    /// Runs the checks on the procedures of the module, once every name is resolved.
    pub(super) fn check_assignment_targets(&mut self) {
        let mut found: Vec<(u16, Span)> = Vec::new();
        for proc in &self.procs {
            if proc.body == u32::MAX {
                continue;
            }
            for node in self.preorder_nodes(NodeId(proc.body)) {
                self.check_stores_of(node, &mut found);
            }
        }
        found.sort_by_key(|(_, span)| span.start);
        for (code, span) in found {
            self.diagnostics.push(code as u32, span);
        }
    }

    fn check_stores_of(&self, node: NodeId, found: &mut Vec<(u16, Span)>) {
        match self.arena.get(node) {
            ExprNode::For { var, .. } | ExprNode::ForEach { var, .. } => {
                if self.needs_a_variable(*var) {
                    found.push((ERR_VARIABLE_REQUIRED, self.spans.get(*var)));
                }
            }
            ExprNode::FileIoStmt { .. } if self.stores_into_variable(node) => {
                for (target, _) in self.assignment_targets(node) {
                    if self.place(target) == Place::Value {
                        found.push((ERR_VARIABLE_REQUIRED, self.spans.get(target)));
                    }
                }
            }
            ExprNode::Assign { target, value } => {
                if self.assigns_whole_array(*target, *value) {
                    found.push((ERR_ASSIGNMENT_TO_ARRAY, self.spans.get(*target)));
                } else if self.assigns_function_result(*target) {
                    found.push((ERR_ASSIGNMENT_TO_FUNCTION, self.spans.get(*target)));
                }
            }
            ExprNode::SetAssign { target, .. } if self.whole_array(*target).is_some() => {
                found.push((ERR_ASSIGNMENT_TO_ARRAY, self.spans.get(*target)));
            }
            ExprNode::Call { func, args } => {
                if let Some(operand) = self.length_operand(*func, *args) {
                    if self.has_no_length(operand) {
                        found.push((ERR_VARIABLE_REQUIRED, self.spans.get(operand)));
                    }
                }
            }
            _ => {}
        }
    }

    fn place(&self, node: NodeId) -> Place {
        match self.arena.get(node) {
            ExprNode::Paren { inner } => self.place(*inner),
            ExprNode::Literal { .. } | ExprNode::BinOp { .. } | ExprNode::UnOp { .. } | ExprNode::TypeOf { .. } => {
                Place::Value
            }
            ExprNode::NameRef { .. } => self.place_of_name(node, 0),
            ExprNode::Call { func, args } => self.place_of_call(*func, *args),
            ExprNode::MemberAccess { base, bang, .. } => self.place_of_member(node, *base, *bang),
            _ => Place::Unknown,
        }
    }

    /// What a resolved name stands for when `given` arguments follow it.
    fn place_of_name(&self, node: NodeId, given: usize) -> Place {
        let Some(resolution) = self.resolutions.get(&node.0) else { return Place::Unknown };
        if self.used_before_declared(node, resolution) {
            return Place::Unknown;
        }
        if self.names_a_constant(resolution) {
            return Place::Value;
        }
        match resolution {
            NameResolution::Local { .. } | NameResolution::Param { .. } | NameResolution::ModuleVar(_) => Place::Variable,
            NameResolution::Proc(index) => {
                let Some(proc) = self.procs.get(*index) else { return Place::Unknown };
                let has_value = matches!(proc.kind, ProcKind::Function | ProcKind::PropGet);
                let required = proc.params.iter().filter(|param| !param.flags.optional).count();
                let property = matches!(proc.kind, ProcKind::PropLet | ProcKind::PropSet);
                if property || has_value && (required..=proc.params.len()).contains(&given) {
                    Place::Value
                } else {
                    Place::Unknown
                }
            }
            NameResolution::External { decl: ExternalDecl::EnumMember { .. }, .. } => Place::Value,
            NameResolution::External { decl: ExternalDecl::Proc(_), .. }
                if matches!(self.sem_types.get(&node.0), Some(SemType::Value(_))) && self.accepts(node, given) =>
            {
                Place::Value
            }
            NameResolution::Builtin | NameResolution::LibraryMember { .. } if self.accepts(node, given) => Place::Value,
            _ => Place::Unknown,
        }
    }

    /// Whether the procedure a name stands for can be called with `given` arguments, as far as
    /// is known; a call that cannot has that error instead.
    fn accepts(&self, node: NodeId, given: usize) -> bool {
        self.callable.get(&node.0).is_none_or(|arity| match arity {
            Arity::Known(count) => given <= *count,
            Arity::Unknown => true,
        })
    }

    fn place_of_call(&self, func: NodeId, args: NodeId) -> Place {
        let given = match self.arena.get(args) {
            ExprNode::ArgList { args } => args.len(),
            _ => return Place::Unknown,
        };
        let place = match self.arena.get(func) {
            ExprNode::NameRef { .. } => self.place_of_name(func, given),
            _ => self.place(func),
        };
        if place != Place::Variable {
            return place;
        }
        match self.declared_type_of_variable(func) {
            Some(VbaType::Array(_)) => Place::Variable,
            Some(VbaType::Variant) => Place::VariantElement,
            // The default member of the object.
            Some(VbaType::Object) => Place::Value,
            _ => Place::Unknown,
        }
    }

    fn place_of_member(&self, node: NodeId, base: NodeId, bang: bool) -> Place {
        match self.sem_types.get(&base.0) {
            Some(SemType::LateBound) if self.names_something(base) => Place::Value,
            Some(SemType::Udt { .. }) if !bang => match self.arena.get(base) {
                ExprNode::WithContext => Place::Variable,
                _ => match self.place(base) {
                    Place::Variable => Place::Variable,
                    _ => Place::Unknown,
                },
            },
            Some(SemType::Namespace(_)) => self.place_of_name(node, 0),
            _ => Place::Unknown,
        }
    }

    /// Whether every name an expression starts from is resolved.
    fn names_something(&self, node: NodeId) -> bool {
        match self.arena.get(node) {
            ExprNode::NameRef { .. } => {
                self.resolutions.get(&node.0).is_some_and(|resolution| *resolution != NameResolution::Unresolved)
            }
            ExprNode::MemberAccess { base, .. } => self.names_something(*base),
            ExprNode::Call { func, .. } => self.names_something(*func),
            ExprNode::Paren { inner } => self.names_something(*inner),
            ExprNode::WithContext => true,
            _ => false,
        }
    }

    /// The declared type of the variable a name stands for.
    fn declared_type_of_variable(&self, node: NodeId) -> Option<VbaType> {
        let resolution = self.resolutions.get(&node.0)?;
        match resolution {
            NameResolution::Local { .. } | NameResolution::Param { .. } | NameResolution::ModuleVar(_) => {
                Some(self.type_of_resolution(None, resolution))
            }
            _ => None,
        }
    }

    /// The element type of the array when `node` names a whole array, and whether its size is fixed.
    fn whole_array(&self, node: NodeId) -> Option<(VbaType, bool)> {
        if !matches!(self.arena.get(node), ExprNode::NameRef { .. }) {
            return None;
        }
        let VbaType::Array(element) = self.declared_type_of_variable(node)? else { return None };
        let fixed = match self.resolutions.get(&node.0)? {
            NameResolution::Local { proc_idx, local_idx } => {
                self.procs.get(*proc_idx)?.locals.get(*local_idx)?.array_dims.is_some()
            }
            NameResolution::ModuleVar(index) => self.module_vars.get(*index)?.array_dims.is_some(),
            _ => false,
        };
        Some((*element, fixed))
    }

    /// Whether `target = value` assigns to an array as a whole what it cannot take. An array of
    /// fixed size takes nothing; another takes an array of the same elements or a Variant, and one
    /// of Byte also a String.
    fn assigns_whole_array(&self, target: NodeId, value: NodeId) -> bool {
        let Some((element, fixed)) = self.whole_array(target) else { return false };
        if fixed {
            return true;
        }
        match self.value_type(value) {
            Some(VbaType::Array(given)) => {
                *given != element
                    && !matches!(*given, VbaType::UserDefined(_))
                    && !matches!(element, VbaType::UserDefined(_))
            }
            Some(VbaType::String) => element != VbaType::Byte,
            Some(VbaType::Variant | VbaType::Object | VbaType::UserDefined(_) | VbaType::Any) | None => false,
            Some(_) => true,
        }
    }

    /// The type of a value, when it is certain.
    fn value_type(&self, node: NodeId) -> Option<VbaType> {
        match self.arena.get(node) {
            ExprNode::Paren { inner } => self.value_type(*inner),
            ExprNode::NameRef { .. } => self.declared_type_of_variable(node),
            ExprNode::Literal { .. } | ExprNode::BinOp { .. } | ExprNode::UnOp { .. } => self.types.get(&node.0).cloned(),
            _ => None,
        }
    }

    /// Whether an assignment stores into the result of a function of the module that is neither a
    /// Variant nor an object.
    fn assigns_function_result(&self, target: NodeId) -> bool {
        let name = match self.arena.get(target) {
            ExprNode::Call { func, .. } => *func,
            _ => target,
        };
        let Some(NameResolution::Proc(index)) = self.resolutions.get(&name.0) else { return false };
        let Some(proc) = self.procs.get(*index).filter(|proc| proc.kind == ProcKind::Function) else { return false };
        match &proc.ret_type {
            VbaType::UserDefined(sym) => {
                let name = self.name_of(*sym);
                self.type_decls.iter().any(|ty| self.name_of(ty.sym_id) == name)
                    || self.enum_decls.iter().any(|en| self.name_of(en.sym_id) == name)
            }
            VbaType::Variant | VbaType::Object => false,
            _ => true,
        }
    }

    /// The operand of `Len` or `LenB`.
    fn length_operand(&self, func: NodeId, args: NodeId) -> Option<NodeId> {
        let ExprNode::NameRef { sym, .. } = self.arena.get(func) else { return None };
        if !matches!(self.name_of(*sym).as_str(), "len" | "lenb") {
            return None;
        }
        match self.arena.get(args) {
            ExprNode::ArgList { args } if args.len() == 1 => Some(args[0]),
            _ => None,
        }
    }

    /// `Len` measures a String or Variant value, or the storage of a variable; an object or a whole
    /// array has neither.
    fn has_no_length(&self, operand: NodeId) -> bool {
        match self.place(operand) {
            Place::Variable => {
                matches!(self.value_type(operand), Some(VbaType::Object | VbaType::Array(_)))
            }
            Place::Value => match self.type_of_value(operand) {
                Some(
                    VbaType::Variant | VbaType::String | VbaType::UserDefined(_) | VbaType::Any | VbaType::Decimal,
                )
                | None => false,
                Some(_) => true,
            },
            Place::VariantElement | Place::Unknown => false,
        }
    }

    /// The type of an expression that is not a variable, when it is certain.
    fn type_of_value(&self, node: NodeId) -> Option<VbaType> {
        let name = match self.arena.get(node) {
            ExprNode::Paren { inner } => return self.type_of_value(*inner),
            ExprNode::Call { func, .. } => *func,
            _ => node,
        };
        match self.resolutions.get(&name.0) {
            Some(NameResolution::Proc(index)) => Some(self.procs.get(*index)?.ret_type.clone()),
            Some(resolution) if self.names_a_constant(resolution) => {
                Some(self.type_of_resolution(None, resolution))
            }
            Some(NameResolution::LibraryMember { .. }) => match self.sem_types.get(&node.0) {
                Some(SemType::Value(ty)) => Some(ty.clone()),
                _ => None,
            },
            _ => self.value_type(node),
        }
    }
}
