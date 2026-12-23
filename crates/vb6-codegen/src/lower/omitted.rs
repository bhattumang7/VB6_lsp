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
use vb6_sema::sema::symbol::{BoundParam, BoundProc, ParamDefault};

/// The push bytes of parameter `i` of `proc` for a call that omits it, and the
/// number of argument bytes they are. `own` says the procedure is declared in
/// the module being lowered.
pub(super) fn omitted_argument(
    ctx: &LowerCtx,
    proc: &BoundProc,
    i: usize,
    own: bool,
    expr_arena: &ExprArena,
) -> Result<(Code, u16), LowerErrorKind> {
    let param = &proc.params[i];
    if !param.flags.optional {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let ty = &param.vba_type;
    match &param.default {
        None => {}
        // A default is written and its value is not known.
        Some(ParamDefault::Unevaluated) => return Err(LowerErrorKind::UnsupportedNode),
        // `Nothing` for an object is not implemented.
        Some(ParamDefault::Nothing) => return Err(LowerErrorKind::UnsupportedType),
        Some(ParamDefault::Value { vba_type, value }) => {
            return default_argument(ctx, proc, i, vba_type, value, own, expr_arena)
        }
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
    let mut root = typed_constant(value, ty, &mut arena)?;
    // The stored word of an `Integer` default is not sign-extended, so a
    // negative one takes the two-byte literal.
    if *ty == VbaType::Integer {
        let word = arena.get(root).w[4] & 0xffff;
        root = arena.alloc(NodeArena::node(1, 6, word, 0, 0, 0));
    }
    Ok(match by_val {
        true => (push_value(&arena, root, Some(ty)), call_arg_bytes(ty)),
        false => (store_number_by_ref(ctx, ty, &arena, root)?, 4),
    })
}

/// What passes the default `value`, of type `source`, to parameter `i`.
fn default_argument(
    ctx: &LowerCtx,
    proc: &BoundProc,
    i: usize,
    source: &VbaType,
    value: &AstLit,
    own: bool,
    expr_arena: &ExprArena,
) -> Result<(Code, u16), LowerErrorKind> {
    let param = &proc.params[i];
    let by_val = param.flags.by_val;
    let ty = match &param.vba_type {
        // A `Variant` holds the value in its own type, as written. The written
        // expression of another module cannot be read here.
        VbaType::Variant if own => {
            let written = written_default(ctx, param, expr_arena)?;
            // TODO(not implemented): no string at all held in a `Variant`.
            if ctx.is_null_string(written) {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            // An operation is passed as its value, which is not the code the
            // operation itself compiles to.
            if written_type(ctx, written, expr_arena).as_ref() != Some(source) {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            return build_call_arg(ctx, proc, i, written, false, expr_arena);
        }
        VbaType::Variant => return Err(LowerErrorKind::UnsupportedType),
        // An omitted object is `Nothing`, which is not implemented.
        VbaType::Object => return Err(LowerErrorKind::UnsupportedType),
        // Only an `Enum` has a value among the named types.
        VbaType::UserDefined(_) => source,
        declared => declared,
    };
    // The sign of a floating-point zero that was negated is left open.
    if let AstLit::Single(v) = *value {
        if v == 0.0 && v.is_sign_negative() {
            return Err(LowerErrorKind::UnsupportedType);
        }
    }
    if let AstLit::Double(v) | AstLit::Date(v) = *value {
        if v == 0.0 && v.is_sign_negative() {
            return Err(LowerErrorKind::UnsupportedType);
        }
    }
    if *ty != VbaType::String {
        return constant_argument(ctx, value, ty, by_val);
    }
    let mut arena = NodeArena::new();
    let root = typed_constant(value, ty, &mut arena)?;
    let code = push_value(&arena, root, Some(ty));
    let code = match by_val {
        true => code,
        false => hold_string(ctx, code, false)?,
    };
    Ok((code, 4))
}

/// The default-value expression the declaration of `param`, a parameter of this
/// module, is written with.
fn written_default(
    ctx: &LowerCtx,
    param: &BoundParam,
    expr_arena: &ExprArena,
) -> Result<NodeId, LowerErrorKind> {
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
        .flatten()
        .ok_or(LowerErrorKind::UnsupportedNode)
}

/// The type of a default written as a literal, a negated number or the name of
/// a constant.
fn written_type(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<VbaType> {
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
