//! Conditions, and the strings a statement keeps in temporaries while it
//! computes a value.

use vb6_sema::sema::VbaType;
use vb6_syntax::frontend::ast::{AstLit, BinOpKind, ExprArena, ExprNode, UnOpKind};
use vb6_syntax::support::arena::NodeId;

use super::coerce::conversion_tag;
use super::assign::{class_string_read, emit_class_string_read};
use super::decl::alloc_concat_temp;
use super::expr::{
    lower_binop, lower_expr, lower_lit, unary_node_opcode, unparenthesized, whole_constant,
};
use super::stmt::{lower_converted, negate_comparison};
use super::variant_operators::{
    emit_computed_string, is_computed_string, is_variable, is_variant_value,
    variant_address, variant_field,
    lower_variant_truth,
    string_bytes, Releases,
};
use super::{
    binop_node_opcode, coerce_assign_value, vba_type_to_node_tag, LowerCtx, LowerErrorKind,
};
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
    if is_variant_value(ctx, id, expr_arena) {
        return variant_condition(ctx, id, expr_arena, false, out);
    }
    releasing(ctx, out, |out| {
        let mut arena = NodeArena::new();
        let root = condition_value(ctx, id, expr_arena, &mut arena)?;
        emit_value(&arena, root, out);
        Ok(())
    })
}

/// Push the opposite of a condition, as `Until` tests it. A comparison is made
/// the other way round; any other `Boolean` is inverted with `Not`, and an
/// `Integer` is compared with zero.
pub(super) fn lower_negated_condition(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if is_variant_value(ctx, id, expr_arena) {
        return variant_condition(ctx, id, expr_arena, true, out);
    }
    releasing(ctx, out, |out| {
        let mut arena = NodeArena::new();
        let root = negated_value(ctx, id, expr_arena, &mut arena)?;
        emit_value(&arena, root, out);
        Ok(())
    })
}

/// Push the truth of a `Variant` condition, inverted for `Until`, and release
/// what was made for it.
fn variant_condition(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    negated: bool,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let mut arena = NodeArena::new();
    let mut releases = Releases::default();
    let mut root = lower_variant_truth(ctx, id, expr_arena, &mut arena, &mut releases)?;
    if negated {
        root = inverted(root, &mut arena)?;
    }
    emit_value(&arena, root, out);
    releases.emit(out);
    Ok(())
}

/// `Not` of a `Boolean`.
fn inverted(value: NodeRef, arena: &mut NodeArena) -> Result<NodeRef, LowerErrorKind> {
    let boolean = vba_type_to_node_tag(&VbaType::Boolean).ok_or(LowerErrorKind::UnsupportedType)?;
    let not = unary_node_opcode(UnOpKind::Not).ok_or(LowerErrorKind::UnsupportedNode)?;
    Ok(arena.alloc(NodeArena::node(not, boolean, value.0, 0, 0, 0)))
}

fn emit_value(arena: &NodeArena, root: NodeRef, out: &mut Code) {
    let mut emitter = Emitter::new(arena);
    emitter.emit_expr(root, 1);
    out.append(&emitter.into_code());
}

/// The value a condition is tested by.
fn condition_value(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let convert_to = match ctx.module.types.get(&id.0) {
        // An object is made a condition through its default member; a
        // `Variant` is handled apart.
        Some(VbaType::Variant | VbaType::Object) => return Err(LowerErrorKind::UnsupportedType),
        Some(VbaType::Boolean | VbaType::Integer) | None => None,
        Some(_) => Some(conversion_tag(&VbaType::Boolean).ok_or(LowerErrorKind::UnsupportedType)?),
    };
    let root = lower_expr(ctx, id, expr_arena, arena)?;
    match convert_to {
        Some(tag) => coerce_assign_value(ctx, id, root, tag, arena),
        None => Ok(root),
    }
}

/// The value a condition is tested by, inverted.
fn negated_value(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let inner = unparenthesized(id, expr_arena);
    if let ExprNode::BinOp { op, lhs, rhs } = expr_arena.get(inner) {
        let boolean = ctx.module.types.get(&inner.0) == Some(&VbaType::Boolean);
        if let Some(negated) = negate_comparison(*op).filter(|_| boolean) {
            let root = lower_binop(ctx, negated, *lhs, *rhs, expr_arena, arena)?;
            // A comparison of constants is a constant, which is inverted as
            // any other value is.
            if whole_constant(arena, root).is_none() {
                return Ok(root);
            }
        }
    }
    let root = condition_value(ctx, id, expr_arena, arena)?;
    // The type of the condition was found above, so it is known here.
    if ctx.module.types.get(&id.0) == Some(&VbaType::Integer) {
        let zero = lower_lit(&AstLit::Int(0), arena)?;
        let equals = binop_node_opcode(BinOpKind::Eq).ok_or(LowerErrorKind::UnsupportedNode)?;
        return Ok(ctx.alloc_comparison(arena, equals, 0, root, zero));
    }
    inverted(root, arena)
}

/// Run `lower` for a statement or a condition, then release the strings it
/// kept in temporaries.
pub(super) fn releasing(
    ctx: &LowerCtx,
    out: &mut Code,
    lower: impl FnOnce(&mut Code) -> Result<(), LowerErrorKind>,
) -> Result<(), LowerErrorKind> {
    releasing_after_move(ctx, out, |out| lower(out).map(|()| 0))
}

/// As [`releasing`], for a statement that moves a value into storage that
/// keeps it: `lower` returns how many of the temporaries it took are handed on
/// that way, and so are not released.
pub(super) fn releasing_after_move(
    ctx: &LowerCtx,
    out: &mut Code,
    lower: impl FnOnce(&mut Code) -> Result<usize, LowerErrorKind>,
) -> Result<(), LowerErrorKind> {
    let outer = ctx.statement_releases.replace(Some(Releases::default()));
    let owned_before = ctx.owned_temps_taken();
    let lowered = lower(out);
    let temps = ctx.statement_releases.replace(outer).unwrap_or_default();
    let moved = lowered?;
    // Where something else is released too, the order of the releases is not
    // implemented.
    let count = temps.strings.len() + temps.objects.len() + temps.variants.len();
    if count != 0 && ctx.owned_temps_taken() - owned_before != ctx.owned_in(&temps) + moved {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    temps.emit(out);
    Ok(())
}

/// How an operand of an operator gets its string.
pub(super) enum StringOperand {
    /// It is read where it is.
    Plain(NodeRef),
    /// It is made by this code, and is then kept in a temporary.
    Made(Code),
    /// It is a class instance's string, read into this temporary by this code.
    Read(Code, i16),
}

/// Whether the string `id` has to be kept in a temporary and released by the
/// statement using it.
pub(super) fn is_kept(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    is_computed_string(ctx, id, expr_arena) || class_string_read(ctx, id, expr_arena).is_some()
}

/// Whether `id` names a `Variant` variable or record field.
fn is_variant_storage(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    is_variable(ctx, id, expr_arena) || variant_field(ctx, id, expr_arena).is_some()
}

/// The new string made of the `Variant` variable `id`, which is read by its
/// address.
pub(super) fn variant_variable_string(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let mut arena = NodeArena::new();
    let source = variant_address(ctx, id, expr_arena, &mut arena)?;
    let target = conversion_tag(&VbaType::String).ok_or(LowerErrorKind::UnsupportedType)?;
    let variant = conversion_tag(&VbaType::Variant).ok_or(LowerErrorKind::UnsupportedType)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(source, 2);
    emitter.emit_conversion(i32::from(target), i32::from(variant));
    Ok(emitter.into_code())
}

/// How a value of a `Case` clause of a `String` subject gets its string.
enum CaseValue {
    Plain(NodeRef),
    Made(Code),
    Read((NodeId, NodeId)),
}

/// The values of one `Case` clause, in source order, where the subject is a
/// `String`. A value that is computed, converted from another type or read
/// from a class instance is kept in a temporary. What the parts of the values
/// need is taken in source order; the temporaries keeping the values are
/// taken and released from the last value to the first.
pub(super) fn string_case_values(
    ctx: &LowerCtx,
    ids: &[NodeId],
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<Vec<NodeRef>, LowerErrorKind> {
    let mut values = Vec::with_capacity(ids.len());
    for &id in ids {
        let id = unparenthesized(id, expr_arena);
        let mut code = Code::new();
        values.push(if let Some(read) = class_string_read(ctx, id, expr_arena) {
            CaseValue::Read(read)
        } else if is_kept(ctx, id, expr_arena) {
            release(ctx, emit_computed_string(ctx, id, expr_arena, &mut code)?);
            CaseValue::Made(code)
        } else {
            match ctx.module.types.get(&id.0) {
                Some(VbaType::String) => CaseValue::Plain(lower_expr(ctx, id, expr_arena, arena)?),
                // The string of a `Variant` made by an operator or a procedure
                // is handed over differently, which is not implemented.
                Some(VbaType::Variant) if is_variant_storage(ctx, id, expr_arena) => {
                    CaseValue::Made(variant_variable_string(ctx, id, expr_arena)?)
                }
                Some(VbaType::Variant) => return Err(LowerErrorKind::UnsupportedType),
                Some(VbaType::Object) | None => return Err(LowerErrorKind::UnsupportedType),
                // Another type's value, a constant's too, is converted when run.
                Some(_) => {
                    let tag = vba_type_to_node_tag(&VbaType::String)
                        .ok_or(LowerErrorKind::UnsupportedType)?;
    let (value, _) = lower_converted(ctx, id, expr_arena, Some(tag), 2)?;
                    CaseValue::Made(value)
                }
            }
        });
    }
    let mut nodes = Vec::with_capacity(values.len());
    for value in values.into_iter().rev() {
        nodes.push(match value {
            CaseValue::Plain(node) => node,
            CaseValue::Made(mut code) => {
                release(ctx, vec![alloc_concat_temp(ctx, &mut code)]);
                string_bytes(&code, arena)
            }
            CaseValue::Read(read) => {
                let mut code = Code::new();
                let temp = emit_class_string_read(ctx, read, &mut code)?;
                release(ctx, vec![temp]);
                string_bytes(&code, arena)
            }
        });
    }
    nodes.reverse();
    Ok(nodes)
}

/// List temporaries for release by the statement, where it releases any.
pub(super) fn release(ctx: &LowerCtx, temps: Vec<i16>) {
    if let Some(releases) = ctx.statement_releases.borrow_mut().as_mut() {
        releases.strings.extend(temps);
    }
}

/// As [`release`], for temporaries of both kinds.
pub(super) fn release_all(ctx: &LowerCtx, temps: Releases) {
    if let Some(releases) = ctx.statement_releases.borrow_mut().as_mut() {
        releases.strings.extend(temps.strings);
        releases.objects.extend(temps.objects);
        releases.variants.extend(temps.variants);
        releases.locks.extend(temps.locks);
    }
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
    let mut operands = Vec::with_capacity(N);
    for id in ids {
        operands.push(string_operand(ctx, id, expr_arena, arena)?);
    }
    let mut nodes = Vec::with_capacity(N);
    for operand in operands {
        nodes.push(keep(ctx, operand, arena));
    }
    nodes.try_into().map(Some).map_err(|_| LowerErrorKind::UnsupportedNode)
}

/// The first part of keeping a string operand: what its own parts need.
fn string_operand(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<StringOperand, LowerErrorKind> {
    let mut code = Code::new();
    Ok(if let Some(read) = class_string_read(ctx, id, expr_arena) {
        let temp = emit_class_string_read(ctx, read, &mut code)?;
        StringOperand::Read(code, temp)
    } else if is_kept(ctx, id, expr_arena) {
        release(ctx, emit_computed_string(ctx, id, expr_arena, &mut code)?);
        StringOperand::Made(code)
    } else {
        StringOperand::Plain(lower_expr(ctx, id, expr_arena, arena)?)
    })
}

/// The second part: the string is put in its temporary, where it needs one,
/// and listed for release.
pub(super) fn keep(ctx: &LowerCtx, operand: StringOperand, arena: &mut NodeArena) -> NodeRef {
    match operand {
        StringOperand::Plain(node) => node,
        StringOperand::Made(mut code) => {
            release(ctx, vec![alloc_concat_temp(ctx, &mut code)]);
            string_bytes(&code, arena)
        }
        StringOperand::Read(code, temp) => {
            release(ctx, vec![temp]);
            string_bytes(&code, arena)
        }
    }
}

/// The first part of an operand a statement or function takes as a string. A
/// number, or a `Variant` variable, is converted to a new string. Nothing is
/// kept until [`keep`] is called.
pub(super) fn string_argument(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<StringOperand, LowerErrorKind> {
    let id = unparenthesized(id, expr_arena);
    match ctx.module.types.get(&id.0) {
        Some(VbaType::String) => return string_operand(ctx, id, expr_arena, arena),
        Some(
            VbaType::Byte
            | VbaType::Boolean
            | VbaType::Integer
            | VbaType::Long
            | VbaType::Single
            | VbaType::Double
            | VbaType::Currency
            | VbaType::Date,
        ) => {}
        Some(VbaType::Variant) if is_variant_storage(ctx, id, expr_arena) => {
            return Ok(StringOperand::Made(variant_variable_string(ctx, id, expr_arena)?));
        }
        // Computed `Variant`, object and fixed-length values are not implemented.
        _ => return Err(LowerErrorKind::UnsupportedType),
    }
    let tag = vba_type_to_node_tag(&VbaType::String).ok_or(LowerErrorKind::UnsupportedType)?;
    let (value, _) = lower_converted(ctx, id, expr_arena, Some(tag), 2)?;
    Ok(StringOperand::Made(value))
}

/// The two strings `InStr` searches. A value of another type is converted to a
/// new string. The parts of both are computed in source order; the temporaries
/// keeping the strings are then taken, and released, for the second string
/// first. A string that has to be kept is refused where the statement would not
/// release it.
pub(super) fn searched_strings(
    ctx: &LowerCtx,
    ids: [NodeId; 2],
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<[NodeRef; 2], LowerErrorKind> {
    let operand = |id: NodeId, arena: &mut NodeArena| -> Result<StringOperand, LowerErrorKind> {
        // `InStr` of a `Variant` is another function, which is not implemented.
        if ctx.module.types.get(&unparenthesized(id, expr_arena).0) == Some(&VbaType::Variant) {
            return Err(LowerErrorKind::UnsupportedType);
        }
        string_argument(ctx, id, expr_arena, arena)
    };
    let operands = [operand(ids[0], arena)?, operand(ids[1], arena)?];
    let kept = operands.iter().any(|operand| !matches!(operand, StringOperand::Plain(_)));
    if kept && ctx.statement_releases.borrow().is_none() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let [first, second] = operands;
    let second = keep(ctx, second, arena);
    let first = keep(ctx, first, arena);
    Ok([first, second])
}
