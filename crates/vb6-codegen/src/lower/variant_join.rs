//! A join whose result is a `Variant`: a `Boolean` or a date joined with a
//! `String`, and any join of such a result. The operands are converted into
//! `Variant`s and every join is made in a temporary, released after the
//! statement.

use vb6_sema::sema::operator_types;

use super::assign::{variable_slot, AssignSite, Slot};
use super::coerce::conversion_tag;
use super::decl::emit_variant_temp_free;
use super::expr::lower_expr;
use super::*;

/// The node of a `&` join.
const JOIN: u16 = 0x24;
/// The node of a `Variant` constant.
const VARIANT_CONSTANT: u16 = 5;
/// The node naming a temporary's frame offset.
const TEMPORARY: u16 = 4;
const VARIANT: u16 = 15;
const STRING: u16 = 16;
/// Marks a conversion whose `Variant` operand is a temporary.
const FROM_TEMPORARY: u32 = 0x200;

/// The type the value of `id` has as an operand of `&`. Only joins differ from
/// the expression's recorded type.
fn operand_type(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<VbaType> {
    match expr_arena.get(id) {
        ExprNode::BinOp { op: BinOpKind::Cat, lhs, rhs } => {
            let left = operand_type(ctx, *lhs, expr_arena)?;
            let right = operand_type(ctx, *rhs, expr_arena)?;
            Some(operator_types(BinOpKind::Cat, &left, &right)?.result)
        }
        _ => ctx.module.types.get(&id.0).cloned(),
    }
}

fn is_variant_join(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    matches!(expr_arena.get(id), ExprNode::BinOp { op: BinOpKind::Cat, .. })
        && operand_type(ctx, id, expr_arena) == Some(VbaType::Variant)
}

/// `s = <variant join>` with a `String` variable `s`.
pub(super) fn assign_variant_join(site: &AssignSite, out: &mut Code) -> Result<bool, LowerErrorKind> {
    let (ctx, expr_arena) = (site.ctx, site.expr_arena);
    if !is_variant_join(ctx, site.value_id, expr_arena) {
        return Ok(false);
    }
    let (target, ty) = site.variable()?;
    if *ty != VbaType::String {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let mut arena = NodeArena::new();
    let mut releases = Vec::new();
    let join = lower_join(ctx, site.value_id, expr_arena, &mut arena, &mut releases)?;
    let value = string_of_temporary(join, &mut arena);
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(value, 2);
    out.append(&emitter.into_code());
    // The new string is moved into the target.
    target.emit_store(ctx, 9, out);
    emit_variant_temp_free(out, &releases);
    Ok(true)
}

/// A `String` made from a temporary `Variant`, which gives its string up.
fn string_of_temporary(value: NodeRef, arena: &mut NodeArena) -> NodeRef {
    let mut node = NodeArena::node(0x78, STRING, value.0, u32::from(VARIANT), 0, 0);
    node.w[1] = FROM_TEMPORARY;
    arena.alloc(node)
}

fn temporary(offset: i16, arena: &mut NodeArena) -> NodeRef {
    arena.alloc(NodeArena::node(TEMPORARY, 0, u32::from(offset as u16), 0, 0, 0))
}

fn lower_join(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    releases: &mut Vec<i16>,
) -> Result<NodeRef, LowerErrorKind> {
    let ExprNode::BinOp { lhs, rhs, .. } = expr_arena.get(id) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let (lhs, rhs) = (*lhs, *rhs);
    // Two constants are joined at compile time, which is not implemented.
    let literal = |id: NodeId| matches!(expr_arena.get(id), ExprNode::Literal { .. });
    if literal(lhs) && literal(rhs) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let left = lower_operand(ctx, lhs, expr_arena, arena, releases)?;
    let right = lower_operand(ctx, rhs, expr_arena, arena, releases)?;
    let offset = ctx.take_temp(10, true);
    releases.push(offset);
    let temp = temporary(offset, arena);
    Ok(arena.alloc(NodeArena::node(JOIN, VARIANT, left.0, right.0, temp.0, 0)))
}

fn lower_operand(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    releases: &mut Vec<i16>,
) -> Result<NodeRef, LowerErrorKind> {
    if is_variant_join(ctx, id, expr_arena) {
        return lower_join(ctx, id, expr_arena, arena, releases);
    }
    if let ExprNode::Literal { lit } = expr_arena.get(id) {
        return lower_constant(ctx, lit, arena);
    }
    // Besides constants and nested joins, only scalar variables are taken.
    if !ctx.is_variable_name(expr_arena, id) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let resolution = ctx.module.resolutions.get(&id.0).ok_or(LowerErrorKind::Unresolved)?;
    let (slot, ty) = variable_slot(ctx, resolution)?;
    // A `Variant` variable is the operand itself: its address is taken as it
    // stands, with no conversion and no temporary.
    if *ty == VbaType::Variant {
        return Ok(variant_variable(ctx, slot, arena));
    }
    let source = match ty {
        VbaType::Boolean
        | VbaType::Byte
        | VbaType::Integer
        | VbaType::Long
        | VbaType::Single
        | VbaType::Double
        | VbaType::Currency
        | VbaType::Date
        | VbaType::String => conversion_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?,
        _ => return Err(LowerErrorKind::UnsupportedType),
    };
    let value = lower_expr(ctx, id, expr_arena, arena)?;
    let temp = temporary(ctx.take_temp(10, false), arena);
    Ok(arena.alloc(NodeArena::node(0x78, VARIANT, value.0, u32::from(source), temp.0, 0)))
}

fn variant_variable(ctx: &LowerCtx, slot: Slot, arena: &mut NodeArena) -> NodeRef {
    let mut address = Code::new();
    slot.emit_address(ctx, &mut address);
    let blob = arena.alloc_code(&address);
    arena.alloc(NodeArena::node(0x7e, VARIANT, blob, address.len() as u32, 0, 0))
}

fn lower_constant(
    ctx: &LowerCtx,
    lit: &AstLit,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let (vt, value): (u32, u64) = match lit {
        AstLit::Int(v) => (2, u64::from(*v as u16)),
        AstLit::Long(v) => (3, u64::from(*v as u32)),
        AstLit::Single(v) => (4, u64::from(v.to_bits())),
        AstLit::Double(v) => (5, v.to_bits()),
        AstLit::Currency(v) => (6, *v as u64),
        AstLit::Date(v) => (7, v.to_bits()),
        AstLit::Str(s) => (8, u64::from(arena.alloc_constant(Constant::Str(s.to_string())))),
        AstLit::Bool(v) => (11, u64::from(*v)),
        AstLit::Empty | AstLit::Null => return Err(LowerErrorKind::UnsupportedNode),
    };
    let temp = temporary(ctx.take_temp(10, false), arena);
    let (low, high) = (value as u32, (value >> 32) as u32);
    Ok(arena.alloc(NodeArena::node(VARIANT_CONSTANT, VARIANT, vt, low, temp.0, high)))
}
