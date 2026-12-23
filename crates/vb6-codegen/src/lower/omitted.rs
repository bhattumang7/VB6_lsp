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
        // procedure is declared; a `Variant` keeps it as written.
        let source = default_type(ctx, default, expr_arena).ok_or(LowerErrorKind::UnsupportedNode)?;
        let as_written = *ty == VbaType::Variant
            || source == *ty
            || (source == VbaType::Integer && *ty == VbaType::Long);
        if as_written {
            return build_call_arg(ctx, proc, i, default, false, expr_arena);
        }
        let value = converted_default(default, ty, expr_arena)?;
        return constant_argument(ctx, &value, ty, param.flags.by_val);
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
        | VbaType::Currency => return constant_argument(ctx, &AstLit::Int(0), ty, by_val),
        // `Nothing` for an object is not implemented.
        _ => return Err(LowerErrorKind::UnsupportedType),
    };
    Ok((code, if by_val { call_arg_bytes(ty) } else { 4 }))
}

/// What passes the number `value` to a parameter of type `ty`.
fn constant_argument(
    ctx: &LowerCtx,
    value: &AstLit,
    ty: &VbaType,
    by_val: bool,
) -> Result<(Code, u16), LowerErrorKind> {
    let mut arena = NodeArena::new();
    let root = typed_constant(value, ty, &mut arena)?;
    Ok(match by_val {
        true => (push_value(&arena, root, Some(ty)), call_arg_bytes(ty)),
        false => (store_number_by_ref(ctx, ty, &arena, root)?, 4),
    })
}

/// The number to convert to `ty` for a default written as a number of another
/// type. A conversion that would have to round, and one from or to a `String`,
/// is not implemented.
fn converted_default(
    id: NodeId,
    ty: &VbaType,
    expr_arena: &ExprArena,
) -> Result<AstLit, LowerErrorKind> {
    /// The largest magnitude up to which every whole number is a `Double`.
    const EXACT: u64 = 1 << 53;
    let (literal, negated) = match expr_arena.get(id) {
        ExprNode::Literal { lit } => (lit, false),
        ExprNode::UnOp { op: UnOpKind::Neg, operand } => match expr_arena.get(*operand) {
            ExprNode::Literal { lit } => (lit, true),
            _ => return Err(LowerErrorKind::UnsupportedType),
        },
        // The value of a named constant of another type.
        _ => return Err(LowerErrorKind::UnsupportedType),
    };
    let sign = if negated { -1.0 } else { 1.0 };
    let number = match *literal {
        AstLit::Int(v) | AstLit::Long(v) => {
            // Whole numbers have no negative zero.
            let v = i64::from(v);
            (if negated { -v } else { v }) as f64
        }
        AstLit::Bool(v) => {
            if v {
                -1.0
            } else {
                0.0
            }
        }
        AstLit::Single(v) => sign * f64::from(v),
        AstLit::Double(v) | AstLit::Date(v) => sign * v,
        AstLit::Currency(v) if v.unsigned_abs() < EXACT => sign * v as f64 / 10_000.0,
        AstLit::Currency(_) | AstLit::Str(_) | AstLit::Empty | AstLit::Null => {
            return Err(LowerErrorKind::UnsupportedType)
        }
    };
    // The sign of a zero that was negated as a floating-point number is left open.
    if number == 0.0 && number.is_sign_negative() {
        return Err(LowerErrorKind::UnsupportedType);
    }
    if *ty == VbaType::Single && f64::from(number as f32) != number {
        return Err(LowerErrorKind::UnsupportedType);
    }
    Ok(AstLit::Double(number))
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
