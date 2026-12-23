//! What differs in the procedures of a class module: where its variables are,
//! how a procedure returns and how the class calls its own procedures.

use vb6_sema::frontend::ast::{ExprArena, ExprNode, NodeId, ProcKind};
use vb6_sema::sema::{BoundModule, BoundProc, VbaType};

use crate::bridge::emit_local_load;
use crate::constants::Constant;
use crate::emit::Emitter;
use crate::module_data::{DataItem, LayoutError};
use crate::node::NodeArena;

use super::result::ResultKind;
use super::{Code, LowerCtx, LowerError, LowerErrorKind};

/// Where the running procedure of a class finds its instance in the frame.
pub(super) const INSTANCE_WORD: u16 = 8;

/// `(index of the item, offset)` for each variable of an instance, or why the
/// instance cannot be laid out.
pub type InstancePlacements = Result<Vec<(usize, u16)>, LayoutError>;

/// What the caller knows of a class being lowered.
#[derive(Clone, Copy)]
pub struct ClassPlaces<'a> {
    /// Places the variables of an instance. It is given every module variable
    /// that has storage, in declaration order.
    pub instance_layout: &'a dyn Fn(&[DataItem]) -> InstancePlacements,
    /// The byte offset of each procedure in the class's function table, by the
    /// procedure's index in the module; `None` where it has no place.
    pub method_slots: &'a [Option<u16>],
}

/// Whether the code that reaches this variable of a class is implemented.
/// Arrays, records and fixed-length strings are not.
pub(super) fn variable_supported(module: &BoundModule, idx: usize) -> bool {
    let var = &module.module_vars[idx];
    var.array_dims.is_none()
        && var.fixed_string_len.is_none()
        && match &var.vba_type {
            VbaType::Array(_) => false,
            VbaType::UserDefined(sym) => {
                module.class_field_info.contains_key(sym)
                    && !module.type_decls.iter().any(|decl| decl.sym_id == *sym)
            }
            _ => true,
        }
}

/// The result type of the class's own `Function` or `Property Get` that
/// `func` names.
pub(super) fn own_function_result<'a>(ctx: &LowerCtx<'a>, func: NodeId) -> Option<&'a VbaType> {
    ctx.class?;
    let (proc, callee) = ctx.procedure(ctx.module.resolutions.get(&func.0)?)?;
    (matches!(callee, Constant::Procedure(_))
        && matches!(proc.kind, ProcKind::Function | ProcKind::PropGet))
    .then_some(&proc.ret_type)
}

/// Whether `id` is a call of an own `Function` whose result is not a
/// `Variant`, with or without an argument list.
pub(super) fn is_own_value_call(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let func = match expr_arena.get(id) {
        ExprNode::Call { func, .. } => *func,
        _ => id,
    };
    own_function_result(ctx, func).is_some_and(|ty| *ty != VbaType::Variant)
}

/// Push the result a called `Function` wrote to the temporary at `temp`. A
/// string or an object reference is moved out of it.
pub(super) fn emit_result_read(
    ty: &VbaType,
    temp: i16,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let moved = match ty {
        VbaType::String => 0x3e,
        VbaType::Object => 0x51,
        _ => {
            let arena = NodeArena::new();
            let mut emitter = Emitter::new(&arena);
            emit_local_load(&mut emitter, ty, temp).map_err(|_| LowerErrorKind::UnsupportedType)?;
            out.append(&emitter.into_code());
            return Ok(());
        }
    };
    out.push(moved);
    out.extend_from_slice(&temp.to_le_bytes());
    Ok(())
}

/// Refuse what a class procedure may hold that is not implemented.
pub(super) fn check_procedure(proc: &BoundProc, expr_arena: &ExprArena) -> Result<(), LowerError> {
    // `Me`, also as the qualifier of a member.
    let mut pending = vec![NodeId(proc.body)];
    while let Some(id) = pending.pop() {
        if matches!(expr_arena.get(id), ExprNode::Me) {
            return Err(LowerErrorKind::UnsupportedNode.at(proc.name_span));
        }
        expr_arena.get(id).for_each_child(&mut |child| pending.push(child));
    }
    if let Some(local) = proc.locals.iter().find(|local| local.is_static) {
        return Err(LowerErrorKind::UnsupportedNode.at(local.name_span));
    }
    // How a `Property Let` or `Set` receives a value declared `ByRef` is not
    // implemented.
    if matches!(proc.kind, ProcKind::PropLet | ProcKind::PropSet) {
        if let Some(value) = proc.params.last().filter(|param| !param.flags.by_val) {
            return Err(LowerErrorKind::UnsupportedNode.at(value.name_span));
        }
    }
    Ok(())
}

/// The instruction that leaves a procedure of a class. A `Function` or
/// `Property Get` copies its result variable to the pointer its caller passed
/// after the arguments, at `result_pointer` in the frame.
pub(super) fn exit_code(
    result: Option<ResultKind>,
    result_pointer: i16,
) -> Result<Vec<u8>, LowerErrorKind> {
    use ResultKind as K;
    let Some(result) = result else {
        return Ok(vec![0x13]);
    };
    let size: u16 = match result {
        K::Byte => 1,
        K::Word => 2,
        K::Long | K::Single | K::String | K::Object => 4,
        K::Double | K::Currency => 8,
        K::Variant => 16,
        K::Array => return Err(LowerErrorKind::UnsupportedType),
    };
    let mut code = vec![0xff, 0x2f];
    code.extend_from_slice(&result_pointer.to_le_bytes());
    code.extend_from_slice(&size.to_le_bytes());
    Ok(code)
}

/// Call the class's own procedure whose place in the function table is `slot`,
/// on the running instance. The arguments are already pushed.
pub(super) fn emit_own_call(slot: u16, out: &mut Code) {
    out.push(0x10);
    out.extend_from_slice(&slot.to_le_bytes());
    out.push_constant(Constant::OwnInterface);
}
