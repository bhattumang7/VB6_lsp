//! The procedures of a class module: which are implemented, and the records and table entries
//! they give the class.

use vb6_image::{ProcCode, Record, Ref};
use vb6_sema::frontend::ast::{ExprNode, NodeId, ProcKind};
use vb6_sema::sema::{BoundModule, BoundProc};

use crate::class_method::{method_places, method_stub, ClassSub, MethodPlace};
use crate::compile::{CompileError, ModuleSource, Unsupported};
use crate::stubs::is_startup_procedure;
use crate::{table_entry, ProcedureKind};

/// The names of the handlers of the events every class has.
const HANDLERS: [&str; 2] = ["class_initialize", "class_terminate"];

/// A class's procedures with their places, in declaration order.
#[derive(Debug, Default)]
pub(crate) struct ClassMethods {
    pub subs: Vec<ClassSub>,
    pub places: Vec<MethodPlace>,
}

impl ClassMethods {
    /// The procedures of the class bound as `bound`. A `Sub` without parameters that does not
    /// handle an event is implemented, in a private class without `Public` variables.
    ///
    /// `qualified` says that a procedure is written `Friend` or `Static`, and `public` that
    /// other programs can see the class.
    pub(crate) fn of(
        source: &ModuleSource,
        bound: &BoundModule,
        public: bool,
        qualified: bool,
    ) -> Result<Self, CompileError> {
        if bound.procs.is_empty() {
            return Ok(Self::default());
        }
        let refused = || {
            let module = source.name.to_owned();
            CompileError::from(Unsupported::ClassMember { module })
        };
        if public || qualified || bound.module_vars.iter().any(|variable| variable.is_public) {
            return Err(refused());
        }
        let subs = bound
            .procs
            .iter()
            .map(|proc| class_sub(source, proc).ok_or_else(refused))
            .collect::<Result<Vec<_>, _>>()?;
        let places = method_places(&[], &subs).map_err(|_| refused())?;
        Ok(ClassMethods { subs, places })
    }

    /// The byte offset of each procedure in the class's function table.
    pub(crate) fn slots(&self) -> Vec<Option<u16>> {
        self.places.iter().map(|place| Some(place.slot)).collect()
    }
}

/// `None` for a procedure that is not implemented.
fn class_sub(source: &ModuleSource, proc: &BoundProc) -> Option<ClassSub> {
    if proc.kind != ProcKind::Sub || proc.body == u32::MAX || !proc.params.is_empty() {
        return None;
    }
    let name = source.context.sym_name(proc.sym_id as usize);
    let handler = HANDLERS.iter().any(|handler| name.eq_ignore_ascii_case(handler));
    // What a procedure named `Main` is called in a class is not implemented.
    if handler || is_startup_procedure(name, ProcedureKind::Sub, 0) || !name.is_ascii() {
        return None;
    }
    if has_attribute(source, NodeId(proc.body)) {
        return None;
    }
    Some(ClassSub {
        name: name.to_owned(),
        public: proc.is_public,
        handles: None,
        parameters: Vec::new(),
    })
}

/// Whether a procedure's body holds an `Attribute` line, which changes the procedure.
fn has_attribute(source: &ModuleSource, body: NodeId) -> bool {
    let mut pending = vec![body];
    while let Some(node) = pending.pop() {
        if matches!(source.arena.get(node), ExprNode::Attribute { .. }) {
            return true;
        }
        source.arena.get(node).for_each_child(&mut |child| pending.push(child));
    }
    false
}

/// The stub record of a class's procedure and the function table entry for it, `at` being
/// where the record goes. `module` and `spelled` are in the project's code page.
pub(crate) fn stub_and_entry(
    module: &[u8],
    spelled: &[u8],
    sub: &ClassSub,
    code: ProcCode,
    at: Ref,
) -> (Record, Ref) {
    (method_stub(module, spelled, sub, code), table_entry(at))
}
