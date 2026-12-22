//! Conditions, and the strings a statement keeps in temporaries while it
//! computes a value.

use vb6_sema::sema::VbaType;
use vb6_syntax::frontend::ast::{ExprArena, ExprNode};
use vb6_syntax::support::arena::NodeId;

use super::coerce::conversion_tag;
use super::assign::{class_string_read, emit_class_string_read};
use super::decl::alloc_concat_temp;
use super::expr::{lower_binop, lower_expr, unparenthesized};
use super::intrinsics::emit_temp_release_list;
use super::stmt::negate_comparison;
use super::variant_operators::{
    emit_computed_string, is_computed_string, is_constant_join, string_bytes,
};
use super::{coerce_assign_value, LowerCtx, LowerErrorKind};
use crate::constants::Code;
use crate::emit::Emitter;
use crate::node::{NodeArena, NodeRef};

/// Push the value of a condition. One that is neither a `Boolean` nor an
/// `Integer` is converted to `Boolean`. The strings made for it are released
/// once it has its value, before the branch that tests it.
pub(super) fn lower_condition(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let convert_to = match ctx.module.types.get(&id.0) {
        // A `Variant` or an object is made a condition in temporaries, or
        // through its default member.
        Some(VbaType::Variant | VbaType::Object) => return Err(LowerErrorKind::UnsupportedType),
        Some(VbaType::Boolean | VbaType::Integer) | None => None,
        Some(_) => Some(conversion_tag(&VbaType::Boolean).ok_or(LowerErrorKind::UnsupportedType)?),
    };
    releasing(ctx, out, |out| {
        let mut arena = NodeArena::new();
        let mut root = lower_expr(ctx, id, expr_arena, &mut arena)?;
        if let Some(tag) = convert_to {
            root = coerce_assign_value(ctx, id, root, tag, &mut arena)?;
        }
        let mut emitter = Emitter::new(&arena);
        emitter.emit_expr(root, 1);
        out.append(&emitter.into_code());
        Ok(())
    })
}

/// Push the opposite of a condition that is a comparison, made by comparing
/// the other way. Returns `false`, pushing nothing, for any other condition.
pub(super) fn lower_negated_condition(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<bool, LowerErrorKind> {
    let ExprNode::BinOp { op, lhs, rhs } = expr_arena.get(id) else {
        return Ok(false);
    };
    let Some(negated) = negate_comparison(*op) else {
        return Ok(false);
    };
    let (lhs, rhs) = (*lhs, *rhs);
    releasing(ctx, out, |out| {
        let mut arena = NodeArena::new();
        let root = lower_binop(ctx, negated, lhs, rhs, expr_arena, &mut arena)?;
        let mut emitter = Emitter::new(&arena);
        emitter.emit_expr(root, 1);
        out.append(&emitter.into_code());
        Ok(())
    })?;
    Ok(true)
}

/// Run `lower` for a statement or a condition, then release the strings it
/// kept in temporaries.
pub(super) fn releasing(
    ctx: &LowerCtx,
    out: &mut Code,
    lower: impl FnOnce(&mut Code) -> Result<(), LowerErrorKind>,
) -> Result<(), LowerErrorKind> {
    let outer = ctx.statement_releases.replace(Some(Vec::new()));
    let owned_before = ctx.owned_temps_taken();
    let lowered = lower(out);
    let temps = ctx.statement_releases.replace(outer).unwrap_or_default();
    lowered?;
    // Where something else is released too, the order of the releases is not
    // implemented.
    if !temps.is_empty() && ctx.owned_temps_taken() - owned_before != temps.len() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    emit_temp_release_list(&temps, out);
    Ok(())
}

/// How an operand of an operator gets its string.
enum StringOperand {
    /// It is read where it is.
    Plain(NodeRef),
    /// It is made by this code, and is then kept in a temporary.
    Made(Code),
    /// It is a class instance's string, read into this temporary by this code.
    Read(Code, i16),
}

/// Whether the string `id` has to be kept in a temporary and released by the
/// statement using it.
fn is_kept(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let made = is_computed_string(ctx, id, expr_arena) && !is_constant_join(ctx, id, expr_arena);
    made || class_string_read(ctx, id, expr_arena).is_some()
}

/// The string operands of an operator, where one of them is a string that has
/// to be kept in a temporary and released. `None` leaves the operands to be
/// lowered as any others are, which is also what happens outside a statement
/// that releases temporaries this way.
///
/// The temporaries of the operands' own parts are taken before those that
/// keep the operands, and are released first.
pub(super) fn kept_string_operands<const N: usize>(
    ctx: &LowerCtx,
    ids: [NodeId; N],
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<Option<[NodeRef; N]>, LowerErrorKind> {
    let ids = ids.map(|id| unparenthesized(id, expr_arena));
    if ctx.statement_releases.borrow().is_none()
        || !ids.into_iter().any(|id| is_kept(ctx, id, expr_arena))
    {
        return Ok(None);
    }
    let release = |temps: Vec<i16>| {
        if let Some(releases) = ctx.statement_releases.borrow_mut().as_mut() {
            releases.extend(temps);
        }
    };
    let mut operands = Vec::with_capacity(N);
    for id in ids {
        let mut code = Code::new();
        operands.push(if let Some(read) = class_string_read(ctx, id, expr_arena) {
            let temp = emit_class_string_read(ctx, read, &mut code)?;
            StringOperand::Read(code, temp)
        } else if is_kept(ctx, id, expr_arena) {
            release(emit_computed_string(ctx, id, expr_arena, &mut code)?);
            StringOperand::Made(code)
        } else {
            StringOperand::Plain(lower_expr(ctx, id, expr_arena, arena)?)
        });
    }
    let nodes: Vec<NodeRef> = operands
        .into_iter()
        .map(|operand| match operand {
            StringOperand::Plain(node) => node,
            StringOperand::Made(mut code) => {
                release(vec![alloc_concat_temp(ctx, &mut code)]);
                string_bytes(&code, arena)
            }
            StringOperand::Read(code, temp) => {
                release(vec![temp]);
                string_bytes(&code, arena)
            }
        })
        .collect();
    nodes.try_into().map(Some).map_err(|_| LowerErrorKind::UnsupportedNode)
}
