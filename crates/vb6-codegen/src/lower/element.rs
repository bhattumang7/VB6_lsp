//! Array elements read in expressions.

use super::*;
use super::assign::variable_slot;
use super::expr::unparenthesized;
use super::stmt::lower_expr_to_bytes_coerced;
use super::variant_operators::VARIANT;

/// Whether `id` is an element of an array variable.
pub(super) fn is_array_element(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let ExprNode::Call { func, args } = expr_arena.get(unparenthesized(id, expr_arena)) else {
        return false;
    };
    !ctx.module.builtins.contains_key(&unparenthesized(id, expr_arena).0)
        && matches!(expr_arena.get(*args), ExprNode::ArgList { args } if !args.is_empty())
        && ctx.module.resolutions.get(&func.0).is_some_and(|resolution| {
            matches!(variable_slot(ctx, resolution), Ok((_, VbaType::Array(_))))
        })
}

/// The instruction locking an array; the one after it unlocks it.
pub(super) const LOCK_ARRAY: usize = 0x20d;
pub(super) const UNLOCK_ARRAY: usize = 0x20e;

/// `a(i, j, …)` used for its value, or `None` when the call is something else.
///
/// A `Variant` element is read as an operand of a `Variant` operator
/// ([`lower_variant_element_operand`]) and as the value of an assignment; other
/// uses of one are refused.
pub(super) fn lower_array_element(
    ctx: &LowerCtx,
    func: NodeId,
    args_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<Option<NodeRef>, LowerErrorKind> {
    let Some(element) = lower_element_reference(ctx, func, args_id, expr_arena, arena, false)? else {
        return Ok(None);
    };
    if arena.get(element).w[0] >> 16 == u32::from(VARIANT) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    Ok(Some(element))
}

/// A `Variant` element as the operand of a `Variant` operator: the operator
/// takes the element's address, as it does a variable's.
pub(super) fn lower_variant_element_operand(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let ExprNode::Call { func, args } = expr_arena.get(unparenthesized(id, expr_arena)) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let element = lower_element_reference(ctx, *func, *args, expr_arena, arena, false)?
        .ok_or(LowerErrorKind::UnsupportedNode)?;
    Ok(arena.alloc(NodeArena::node(0x11, VARIANT, element.0, 0, 0, 0)))
}

/// The reference to an element of an array variable.
///
/// The indices are pushed in order as `Long`s, then the array's address; the
/// element is loaded by a `0x69` node, which takes the instruction for the
/// element type, the number of indices and the use made of the element.
///
/// With `lock`, a dynamic array is locked until the statement ends, so that the
/// element cannot move while a procedure holds its address.
pub(super) fn lower_element_reference(
    ctx: &LowerCtx,
    func: NodeId,
    args_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    lock: bool,
) -> Result<Option<NodeRef>, LowerErrorKind> {
    let Some(resolution) = ctx.module.resolutions.get(&func.0) else {
        return Ok(None);
    };
    let Ok((slot, VbaType::Array(element))) = variable_slot(ctx, resolution) else {
        return Ok(None);
    };
    let ExprNode::ArgList { args } = expr_arena.get(args_id) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    // The declared number of dimensions and, for `String * n`, the length.
    let (dimensions, fixed_length) = match resolution {
        NameResolution::Local { local_idx, .. } => {
            let local = &ctx.proc.locals[*local_idx];
            (local.array_dims, local.fixed_string_len)
        }
        other => ctx
            .module_variable(other)
            .map_or((None, None), |(variable, _)| (variable.array_dims, variable.fixed_string_len)),
    };
    // `a()` names the whole array.
    if args.is_empty() || dimensions.is_some_and(|d| usize::from(d) != args.len()) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // Elements that are fixed-length strings, records or objects are not read.
    if fixed_length.is_some() || matches!(**element, VbaType::Object) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let tag = vba_type_to_node_tag(element).ok_or(LowerErrorKind::UnsupportedType)?;
    let count = u16::try_from(args.len()).map_err(|_| LowerErrorKind::UnsupportedNode)?;
    let mut code = Code::new();
    for &index in args {
        code.append(&lower_expr_to_bytes_coerced(ctx, index, expr_arena, Some(8))?);
    }
    slot.emit_address(ctx, &mut code);
    if lock && dimensions.is_none() {
        lock_array(ctx, &mut code)?;
    }
    let offset = arena.alloc_code(&code);
    let address = arena.alloc(NodeArena::node(0x7e, 8, offset, code.len() as u32, 0, 0));
    let mut node = NodeArena::node(0x69, tag, address.0, 0, 0, 0);
    // Flag 1: the node refers to storage, as a variable does.
    node.w[1] = 1;
    node.w[8] = u32::from(count);
    Ok(Some(arena.alloc(node)))
}

/// Lock the array whose address is on the stack, keeping in a temporary what
/// the statement unlocks it by.
fn lock_array(ctx: &LowerCtx, code: &mut Code) -> Result<(), LowerErrorKind> {
    let mut releases = ctx.statement_releases.borrow_mut();
    let releases = releases.as_mut().ok_or(LowerErrorKind::UnsupportedNode)?;
    let temp = ctx.take_temp(2, false);
    let arena = NodeArena::new();
    let mut emitter = Emitter::new(&arena);
    emitter.emit_opcode_with_operand(LOCK_ARRAY, temp as u16);
    code.append(&emitter.into_code());
    releases.locks.push(temp);
    Ok(())
}
