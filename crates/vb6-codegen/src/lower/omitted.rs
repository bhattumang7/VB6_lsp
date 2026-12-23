//! What a call passes for an `Optional` parameter it gives no argument: the
//! parameter's default, or, without one, zero, an empty string, or for a
//! `Variant` the value `IsMissing` recognises.

use super::arguments::{build_call_arg, hold_string, store_number_by_ref};
use super::decl::call_arg_bytes;
use super::expr::typed_constant;
use super::intrinsics::push_value;
use super::variant_operators::{is_constant_name, missing_by_reference, missing_by_value};
use super::*;
use crate::constants::Code;
use vb6_sema::frontend::ast::{AstLit, UnOpKind};
use vb6_sema::sema::symbol::{BoundParam, BoundProc};

/// The push bytes of parameter `i` of `proc`, a procedure of this module, for a
/// call that omits it, and the number of argument bytes they are.
pub(super) fn omitted_argument(
    ctx: &LowerCtx,
    proc: &BoundProc,
    i: usize,
    expr_arena: &ExprArena,
) -> Result<(Code, u16), LowerErrorKind> {
    let param = &proc.params[i];
    if !param.flags.optional {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let ty = &param.vba_type;
    if let Some(default) = default_of(ctx, param, expr_arena)? {
        // A default of another type is converted to the parameter's when the
        // procedure is declared. Only the conversions that leave the call the
        // same as one that writes the value out are implemented.
        let source = default_type(ctx, default, expr_arena).ok_or(LowerErrorKind::UnsupportedNode)?;
        let same = *ty == VbaType::Variant
            || source == *ty
            || (source == VbaType::Integer && *ty == VbaType::Long);
        if !same {
            return Err(LowerErrorKind::UnsupportedType);
        }
        return build_call_arg(ctx, proc, i, default, false, expr_arena);
    }
    let by_val = param.flags.by_val;
    let code = match ty {
        VbaType::Variant if by_val => missing_by_value(ctx)?,
        VbaType::Variant => missing_by_reference(ctx)?,
        // No string at all, which is not the literal `""`.
        VbaType::String => {
            let mut arena = NodeArena::new();
            let root = arena.alloc(NodeArena::node(1, 0x10, 0, 0, 0, 0));
            let code = push_value(&arena, root, Some(ty));
            match by_val {
                true => code,
                false => hold_string(ctx, code, false)?,
            }
        }
        VbaType::Byte
        | VbaType::Boolean
        | VbaType::Integer
        | VbaType::Long
        | VbaType::Single
        | VbaType::Double
        | VbaType::Date
        | VbaType::Currency => {
            let mut arena = NodeArena::new();
            let root = typed_constant(&AstLit::Int(0), ty, &mut arena)?;
            match by_val {
                true => push_value(&arena, root, Some(ty)),
                false => store_number_by_ref(ctx, ty, &arena, root)?,
            }
        }
        // `Nothing` for an object is not implemented.
        _ => return Err(LowerErrorKind::UnsupportedType),
    };
    Ok((code, if by_val { call_arg_bytes(ty) } else { 4 }))
}

/// The default-value expression the declaration of `param` gives, if any.
fn default_of(
    ctx: &LowerCtx,
    param: &BoundParam,
    expr_arena: &ExprArena,
) -> Result<Option<NodeId>, LowerErrorKind> {
    (0..expr_arena.len() as u32)
        .map(NodeId)
        .find_map(|id| match expr_arena.get(id) {
            ExprNode::ParamDef { name, default, .. }
                if *name == param.sym_id && ctx.module.node_spans.get(id) == param.name_span =>
            {
                Some(*default)
            }
            _ => None,
        })
        .ok_or(LowerErrorKind::UnsupportedNode)
}

/// The type of a default written as a literal, a negated number or the name of
/// a constant.
fn default_type(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<VbaType> {
    let literal_type = |literal: &AstLit| match literal {
        AstLit::Int(_) => VbaType::Integer,
        AstLit::Long(_) => VbaType::Long,
        AstLit::Single(_) => VbaType::Single,
        AstLit::Double(_) => VbaType::Double,
        AstLit::Currency(_) => VbaType::Currency,
        AstLit::Date(_) => VbaType::Date,
        AstLit::Str(_) => VbaType::String,
        AstLit::Bool(_) => VbaType::Boolean,
        AstLit::Empty | AstLit::Null => VbaType::Variant,
    };
    match expr_arena.get(id) {
        ExprNode::Literal { lit } => Some(literal_type(lit)),
        ExprNode::UnOp { op: UnOpKind::Neg, operand } => match expr_arena.get(*operand) {
            // `-32768` is read as a `Long` negated, so its type is left open.
            ExprNode::Literal { lit: AstLit::Long(32768) } => None,
            ExprNode::Literal {
                lit:
                    lit @ (AstLit::Int(_)
                    | AstLit::Long(_)
                    | AstLit::Single(_)
                    | AstLit::Double(_)
                    | AstLit::Currency(_)),
            } => Some(literal_type(lit)),
            _ => None,
        },
        _ if is_constant_name(ctx, id) => ctx.module.types.get(&id.0).cloned(),
        _ => None,
    }
}
