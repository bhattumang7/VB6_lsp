//! Operators whose result is a `Variant`: arithmetic, logical, comparison,
//! pattern and join operators with a `Variant` operand, and the join of a
//! `Boolean` or a date with a `String`. The other operands are converted into
//! `Variant`s and every operator leaves its result in a temporary. A result
//! that owns a string is released after the statement, in the order in which
//! the results are used.

use vb6_sema::sema::operator_types;

use super::assign::{emit_variant_move, variable_slot, AssignSite, Slot};
use super::coerce::conversion_tag;
use super::decl::emit_variant_temp_free;
use super::expr::lower_expr;
use super::*;

/// The node of a `Variant` constant.
const VARIANT_CONSTANT: u16 = 5;
/// The node naming a temporary's frame offset.
const TEMPORARY: u16 = 4;
/// The node of a conversion.
const CONVERSION: u16 = 0x78;
/// The node of `^`.
const POWER: u16 = 0x1a;
const VARIANT: u16 = 15;
const STRING: u16 = 16;
/// Marks a conversion whose `Variant` operand is a temporary.
const FROM_TEMPORARY: u32 = 0x200;
/// Marks a constant compared with a `Variant` as keeping its own type.
const TYPED_CONSTANT: u32 = 0x4000;
/// Marks a converted value compared with a `Variant` as keeping its own type.
const TYPED_CONVERSION: u32 = 0x8000;

/// An operator's result or one of its operands.
struct Value {
    node: NodeRef,
    /// The temporary to release once the value has been used.
    owned: Option<i16>,
}

/// The expression inside any parentheses around an operator.
fn without_grouping(id: NodeId, expr_arena: &ExprArena) -> NodeId {
    let mut inner = id;
    while let ExprNode::Paren { inner: next } = expr_arena.get(inner) {
        inner = *next;
    }
    if matches!(expr_arena.get(inner), ExprNode::BinOp { .. }) {
        inner
    } else {
        id
    }
}

/// The type the value of `id` has as an operand. Only operators differ from
/// the expression's recorded type.
fn operand_type(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<VbaType> {
    match expr_arena.get(without_grouping(id, expr_arena)) {
        ExprNode::BinOp { op, lhs, rhs } if *op != BinOpKind::Is => {
            let left = operand_type(ctx, *lhs, expr_arena)?;
            let right = operand_type(ctx, *rhs, expr_arena)?;
            Some(operator_types(*op, &left, &right)?.result)
        }
        _ => ctx.module.types.get(&id.0).cloned(),
    }
}

fn is_variant_operator(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    matches!(expr_arena.get(without_grouping(id, expr_arena)), ExprNode::BinOp { op, .. } if *op != BinOpKind::Is)
        && operand_type(ctx, id, expr_arena) == Some(VbaType::Variant)
}

/// `x = <Variant operator>` with a variable `x`.
pub(super) fn assign_variant_operator(
    site: &AssignSite,
    out: &mut Code,
) -> Result<bool, LowerErrorKind> {
    let (ctx, expr_arena) = (site.ctx, site.expr_arena);
    if !is_variant_operator(ctx, site.value_id, expr_arena) {
        return Ok(false);
    }
    let (target, ty) = site.variable()?;
    // The target's type tag and store context; a `Variant` takes the result
    // as it is.
    let conversion = match ty {
        VbaType::Variant if matches!(target, Slot::ByRef(_)) => {
            return Err(LowerErrorKind::UnsupportedNode)
        }
        VbaType::Variant => None,
        VbaType::Object => return Err(LowerErrorKind::UnsupportedType),
        _ => {
            let tag = conversion_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?;
            // A new string is moved into the target.
            let store = if *ty == VbaType::String {
                9
            } else {
                load_store_ctx(ty).ok_or(LowerErrorKind::UnsupportedType)?
            };
            Some((tag, store))
        }
    };

    let mut arena = NodeArena::new();
    let mut releases = Vec::new();
    let id = without_grouping(site.value_id, expr_arena);
    let value = lower_operator(ctx, id, expr_arena, &mut arena, &mut releases)?;
    match conversion {
        None => {
            let mut emitter = Emitter::new(&arena);
            emitter.emit_expr(value.node, 2);
            out.append(&emitter.into_code());
            emit_variant_move(ctx, target, out)?;
        }
        Some((tag, store)) => {
            releases.extend(value.owned);
            let mut node = NodeArena::node(CONVERSION, tag, value.node.0, u32::from(VARIANT), 0, 0);
            if tag == STRING {
                node.w[1] = FROM_TEMPORARY;
            }
            let node = arena.alloc(node);
            let mut emitter = Emitter::new(&arena);
            let on_fpu = emitter.emit_expr(node, 2) != 0;
            target.store_with(ctx, store, on_fpu, &mut emitter);
            out.append(&emitter.into_code());
        }
    }
    if !releases.is_empty() {
        emit_variant_temp_free(out, &releases);
    }
    Ok(true)
}

fn temporary(offset: i16, arena: &mut NodeArena) -> NodeRef {
    arena.alloc(NodeArena::node(TEMPORARY, 0, u32::from(offset as u16), 0, 0, 0))
}

/// An operator with a `Variant` result. The temporaries are taken in this
/// order: those inside the left operand, those inside the right one, those of
/// the two conversions, then the result's.
fn lower_operator(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    releases: &mut Vec<i16>,
) -> Result<Value, LowerErrorKind> {
    let ExprNode::BinOp { op, lhs, rhs } = expr_arena.get(id) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let op = *op;
    let (lhs, rhs) = (without_grouping(*lhs, expr_arena), without_grouping(*rhs, expr_arena));
    let left_type = operand_type(ctx, lhs, expr_arena).ok_or(LowerErrorKind::Unresolved)?;
    let right_type = operand_type(ctx, rhs, expr_arena).ok_or(LowerErrorKind::Unresolved)?;
    let types =
        operator_types(op, &left_type, &right_type).ok_or(LowerErrorKind::UnsupportedType)?;
    let comparison = is_comparison_op(op);
    // Every operand of such an operator is taken as a `Variant`; only a
    // comparison or a pattern match of other types has another kind of result.
    if types.left != VbaType::Variant
        || types.right != VbaType::Variant
        || types.swapped
        || types.concatenates
    {
        return Err(LowerErrorKind::UnsupportedType);
    }
    // Two constants are computed at compile time, which is not implemented.
    let literal = |id: NodeId| matches!(expr_arena.get(id), ExprNode::Literal { .. });
    if literal(lhs) && literal(rhs) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let opcode = match op {
        BinOpKind::Pow => POWER,
        _ => binop_node_opcode(op).ok_or(LowerErrorKind::UnsupportedNode)?,
    };

    let mut nested = |id: NodeId, arena: &mut NodeArena| {
        is_variant_operator(ctx, id, expr_arena)
            .then(|| lower_operator(ctx, id, expr_arena, arena, releases))
            .transpose()
    };
    let left = nested(lhs, arena)?;
    let right = nested(rhs, arena)?;
    let operand = |done: Option<Value>, id: NodeId, arena: &mut NodeArena| match done {
        Some(value) => Ok(value),
        None => lower_operand(ctx, id, comparison, expr_arena, arena),
    };
    let left = operand(left, lhs, arena)?;
    let right = operand(right, rhs, arena)?;
    releases.extend(left.owned);
    releases.extend(right.owned);

    let offset = ctx.take_temp(10, true);
    let temp = temporary(offset, arena);
    let mut node = NodeArena::node(opcode, VARIANT, left.node.0, right.node.0, temp.0, 0);
    if comparison && ctx.compares_text() {
        node = NodeArena::text_comparison(node);
    }
    // Only sums and joins can make a string.
    let owned = matches!(op, BinOpKind::Add | BinOpKind::Cat).then_some(offset);
    Ok(Value { node: arena.alloc(node), owned })
}

/// An operand that is not itself a `Variant` operator: a constant or a
/// variable.
fn lower_operand(
    ctx: &LowerCtx,
    id: NodeId,
    compared: bool,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<Value, LowerErrorKind> {
    let plain = |node| Ok(Value { node, owned: None });
    if let ExprNode::Literal { lit } = expr_arena.get(id) {
        return plain(lower_constant(ctx, lit, compared, arena)?);
    }
    if !ctx.is_variable_name(expr_arena, id) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let resolution = ctx.module.resolutions.get(&id.0).ok_or(LowerErrorKind::Unresolved)?;
    let (slot, ty) = variable_slot(ctx, resolution)?;
    // A `Variant` variable is the operand itself: its address is taken as it
    // stands, with no conversion and no temporary.
    if *ty == VbaType::Variant {
        return plain(variant_variable(ctx, slot, arena));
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
    let mut node = NodeArena::node(CONVERSION, VARIANT, value.0, u32::from(source), temp.0, 0);
    if compared {
        node.w[1] |= TYPED_CONVERSION;
    }
    plain(arena.alloc(node))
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
    compared: bool,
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
    let mut node = NodeArena::node(VARIANT_CONSTANT, VARIANT, vt, low, temp.0, high);
    if compared {
        node.w[1] |= TYPED_CONSTANT;
    }
    Ok(arena.alloc(node))
}
