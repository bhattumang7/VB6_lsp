//! `ByVal` written at an argument of a call.
//!
//! It makes a `Declare` with a `ByRef` parameter take the value. Any other procedure has to
//! declare the parameter `ByVal` itself; there the word changes nothing.

use super::Binder;
use crate::frontend::ast::{ExprNode, NodeId, Span};
use crate::sema::project::{MemberStatus, Passing};
use crate::sema::symbol::NameResolution;

/// "Type mismatch" (13).
pub const ERR_TYPE_MISMATCH: u16 = 13;
/// "Array argument must be ByRef" (40096).
pub const ERR_ARRAY_ARGUMENT_BYVAL: u16 = 40096;

impl Binder<'_> {
    /// Runs the check on the procedures of the module, once every name is resolved.
    pub(super) fn check_by_val_arguments(&mut self) {
        let mut found: Vec<(u16, Span)> = Vec::new();
        for proc in self.procs.iter().filter(|proc| proc.body != u32::MAX) {
            for node in self.preorder_nodes(NodeId(proc.body)) {
                if let ExprNode::Call { func, args } | ExprNode::CallStmt { callee: func, args } = self.arena.get(node) {
                    found.extend(self.by_val_error(*func, *args));
                }
            }
        }
        found.sort_by_key(|(_, span)| span.start);
        for (code, span) in found {
            self.diagnostics.push(code as u32, span);
        }
    }

    /// The error of the first argument of a call whose `ByVal` is wrong.
    fn by_val_error(&self, func: NodeId, args: NodeId) -> Option<(u16, Span)> {
        let ExprNode::ArgList { args } = self.arena.get(args) else { return None };
        args.iter().enumerate().find_map(|(index, arg)| {
            let (value, name) = match self.arena.get(*arg) {
                ExprNode::NamedArg { name, value } => (*value, Some(self.name_of(*name))),
                _ => (*arg, None),
            };
            if !self.spans.is_by_val(value) {
                return None;
            }
            // An object known only when the program runs takes no `ByVal`.
            let late_bound = self.member_status.get(&func.0) == Some(&MemberStatus::LateBound);
            let code = match self.passing_of(func, index, name.as_deref()) {
                Some(Passing::Array) => ERR_ARRAY_ARGUMENT_BYVAL,
                Some(Passing::ByRef | Passing::ParamArray) => ERR_TYPE_MISMATCH,
                None if late_bound => ERR_TYPE_MISMATCH,
                Some(Passing::ByVal) | None => return None,
            };
            Some((code, self.spans.get(value)))
        })
    }

    /// How the procedure `func` names takes an argument; `None` if that is not known, or if it
    /// is a `Declare` that takes the value.
    fn passing_of(&self, func: NodeId, index: usize, name: Option<&str>) -> Option<Passing> {
        match self.resolutions.get(&func.0)? {
            NameResolution::Proc(proc) => {
                let proc = &self.procs[*proc];
                let params: Vec<_> = proc.params.iter().map(|p| (p.flags, self.name_of(p.sym_id))).collect();
                Passing::of_argument(&params, index, name)
                    .filter(|passing| proc.import.is_none() || *passing != Passing::ByRef)
            }
            callee @ NameResolution::External { .. } => self.project?.0.passing(callee, index, name),
            _ => None,
        }
    }
}
