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
use super::element::{is_array_element, lower_variant_element_operand};
use super::decl::{member_access_base_is_class, single_index};
use super::expr::{lower_expr, unparenthesized};
use super::project::names_procedure;
use super::*;

/// The node of a `Variant` constant.
const VARIANT_CONSTANT: u16 = 5;
/// The node naming a temporary's frame offset.
const TEMPORARY: u16 = 4;
/// The node of a conversion.
const CONVERSION: u16 = 0x78;
/// The node of `^`.
const POWER: u16 = 0x1a;
pub(super) const VARIANT: u16 = 15;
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

/// The expression inside any parentheses around an operator or a constant.
fn without_grouping(id: NodeId, expr_arena: &ExprArena) -> NodeId {
    let mut inner = id;
    while let ExprNode::Paren { inner: next } = expr_arena.get(inner) {
        inner = *next;
    }
    if matches!(expr_arena.get(inner), ExprNode::BinOp { .. } | ExprNode::Literal { .. }) {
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
            emit_variant_move(ctx, target, out);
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

/// `x = <number>` with a `Variant` `x`: the number is made into a `Variant` in
/// a temporary, which is moved into the target. Returns `false`, with nothing
/// written, for a value that is not a number.
pub(super) fn assign_number_to_variant(
    site: &AssignSite,
    target: Slot,
    out: &mut Code,
) -> Result<bool, LowerErrorKind> {
    let (ctx, expr_arena) = (site.ctx, site.expr_arena);
    let id = unparenthesized(site.value_id, expr_arena);
    let number = match expr_arena.get(id) {
        ExprNode::Literal { lit } => !matches!(lit, AstLit::Str(_)),
        _ if is_constant_name(ctx, id) || is_variable(ctx, id, expr_arena) => {
            is_numeric(operand_type(ctx, id, expr_arena))
        }
        _ => is_number_value(ctx, id, expr_arena),
    };
    if !number {
        return Ok(false);
    }
    let mut arena = NodeArena::new();
    let value = lower_operand(ctx, id, false, expr_arena, &mut arena)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(value.node, 2);
    out.append(&emitter.into_code());
    emit_variant_move(ctx, target, out);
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
    let opcode = match op {
        BinOpKind::Pow => POWER,
        _ => binop_node_opcode(op).ok_or(LowerErrorKind::UnsupportedNode)?,
    };

    // `Empty` and `Null` are `Variant`s already: their temporaries are taken
    // where they are written, ahead of the other constants'.
    let mut nested = |id: NodeId, arena: &mut NodeArena| {
        if is_variant_operator(ctx, id, expr_arena) {
            return lower_operator(ctx, id, expr_arena, arena, releases).map(Some);
        }
        match expr_arena.get(id) {
            ExprNode::Literal { lit: lit @ (AstLit::Empty | AstLit::Null) } => {
                let node = lower_constant(ctx, lit, false, arena)?;
                Ok(Some(Value { node, owned: None }))
            }
            _ => Ok(None),
        }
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

fn is_numeric(ty: Option<VbaType>) -> bool {
    matches!(
        ty,
        Some(
            VbaType::Boolean
                | VbaType::Byte
                | VbaType::Integer
                | VbaType::Long
                | VbaType::Single
                | VbaType::Double
                | VbaType::Currency
                | VbaType::Date
        )
    )
}

/// Whether `id` names a variable, not a constant or a procedure.
fn is_variable(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    ctx.is_variable_name(expr_arena, id) && !names_procedure(ctx.module.resolutions.get(&id.0))
}

fn is_constant_name(ctx: &LowerCtx, id: NodeId) -> bool {
    ctx.module.resolutions.get(&id.0).is_some_and(|r| ctx.is_constant(r))
}

/// A constant or a variable: taken as it stands, with nothing made on the way.
fn is_simple(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let id = unparenthesized(id, expr_arena);
    matches!(expr_arena.get(id), ExprNode::Literal { .. })
        || is_array_element(ctx, id, expr_arena)
        || is_constant_name(ctx, id)
        || is_variable(ctx, id, expr_arena)
}

/// Whether `id` is a number whose value is complete once computed: nothing it
/// makes on the way has to be released.
fn is_number_value(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let id = unparenthesized(id, expr_arena);
    if !is_numeric(operand_type(ctx, id, expr_arena)) {
        return false;
    }
    // A part of an operator or argument of a conversion: a number as above, or
    // a constant or variable of any type but an object.
    let part = |id: NodeId| {
        is_number_value(ctx, id, expr_arena)
            || (is_simple(ctx, id, expr_arena)
                && operand_type(ctx, id, expr_arena) != Some(VbaType::Object))
    };
    if is_simple(ctx, id, expr_arena) || names_procedure(ctx.module.resolutions.get(&id.0)) {
        return true;
    }
    match expr_arena.get(id) {
        ExprNode::BinOp { op, lhs, rhs } if *op != BinOpKind::Is => part(*lhs) && part(*rhs),
        ExprNode::UnOp { operand, .. } => part(*operand),
        ExprNode::MemberAccess { base, .. } => {
            !member_access_base_is_class(ctx.module, *base)
        }
        ExprNode::Call { func, args } => match ctx.module.builtins.get(&id.0) {
            None => names_procedure(ctx.module.resolutions.get(&func.0)),
            Some(BuiltinCall::Convert(_)) => single_index(*args, expr_arena).is_some_and(part),
            // `Len`, `Abs` and the like of a constant are not implemented.
            Some(BuiltinCall::Unary(_)) => single_index(*args, expr_arena)
                .is_some_and(|arg| uses_variable(ctx, arg, expr_arena) && part(arg)),
            Some(_) => false,
        },
        _ => false,
    }
}

/// Whether `id` reads a variable, so is not a constant.
fn uses_variable(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let id = unparenthesized(id, expr_arena);
    is_variable(ctx, id, expr_arena)
        || is_array_element(ctx, id, expr_arena)
        || match expr_arena.get(id) {
            ExprNode::BinOp { lhs, rhs, .. } => {
                uses_variable(ctx, *lhs, expr_arena) || uses_variable(ctx, *rhs, expr_arena)
            }
            ExprNode::UnOp { operand, .. } => uses_variable(ctx, *operand, expr_arena),
            _ => false,
        }
}

/// Whether `id` is the join of two strings that are constants or variables.
fn is_simple_join(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    match expr_arena.get(unparenthesized(id, expr_arena)) {
        ExprNode::BinOp { op: BinOpKind::Cat | BinOpKind::Add, lhs, rhs } => {
            operand_type(ctx, id, expr_arena) == Some(VbaType::String)
                && [*lhs, *rhs].iter().all(|&part| {
                    ctx.module.types.get(&part.0) == Some(&VbaType::String)
                        && is_simple(ctx, part, expr_arena)
                })
        }
        _ => false,
    }
}

/// An operand that is not itself a `Variant` operator: a constant, a variable
/// or a computed value.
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
    let constant_name = is_constant_name(ctx, id);
    let variable = !constant_name && is_variable(ctx, id, expr_arena);
    let ty = if variable {
        let resolution = ctx.module.resolutions.get(&id.0).ok_or(LowerErrorKind::Unresolved)?;
        let (slot, ty) = variable_slot(ctx, resolution)?;
        // A `Variant` variable is the operand itself: its address is taken as
        // it stands, with no conversion and no temporary.
        if *ty == VbaType::Variant {
            return plain(variant_variable(ctx, slot, arena));
        }
        ty.clone()
    } else if is_array_element(ctx, id, expr_arena) {
        let ty = operand_type(ctx, id, expr_arena).ok_or(LowerErrorKind::Unresolved)?;
        // A `Variant` element is the operand itself, as a variable is.
        if ty == VbaType::Variant {
            return plain(lower_variant_element_operand(ctx, id, expr_arena, arena)?);
        }
        ty
    } else if constant_name || is_number_value(ctx, id, expr_arena) || is_simple_join(ctx, id, expr_arena)
    {
        operand_type(ctx, id, expr_arena).ok_or(LowerErrorKind::Unresolved)?
    } else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let source = match &ty {
        VbaType::String => conversion_tag(&ty).ok_or(LowerErrorKind::UnsupportedType)?,
        _ if is_numeric(Some(ty.clone())) => {
            conversion_tag(&ty).ok_or(LowerErrorKind::UnsupportedType)?
        }
        _ => return Err(LowerErrorKind::UnsupportedType),
    };
    let value = lower_expr(ctx, id, expr_arena, arena)?;
    // A value made of constants alone, and computed now, is one constant.
    if !variable {
        if let Some((vt, bits)) = constant_value(arena, value, &ty) {
            return plain(variant_constant(ctx, vt, bits, compared, arena));
        }
    }
    // The `Variant` made of a computed string owns it.
    // A `String` element is borrowed, as a variable is.
    let owns = !variable
        && !constant_name
        && !is_array_element(ctx, id, expr_arena)
        && ty == VbaType::String;
    let offset = ctx.take_temp(10, owns);
    let temp = temporary(offset, arena);
    let mut node = NodeArena::node(CONVERSION, VARIANT, value.0, u32::from(source), temp.0, 0);
    if compared {
        node.w[1] |= TYPED_CONVERSION;
    }
    Ok(Value { node: arena.alloc(node), owned: owns.then_some(offset) })
}

/// The `Variant` type and value of a node that is a constant of type `ty`.
fn constant_value(arena: &NodeArena, node: NodeRef, ty: &VbaType) -> Option<(u32, u64)> {
    let raw = *arena.get(node);
    let bits = u64::from(raw.w[4]) | (u64::from(raw.w[5]) << 32);
    let whole = u64::from(raw.w[4]);
    Some(match (raw.opcode(), ty) {
        (1, VbaType::Boolean) => (11, u64::from(raw.w[4] != 0)),
        (1, VbaType::Byte) => (17, whole & 0xff),
        (1, VbaType::Integer) => (2, whole & 0xffff),
        (1, VbaType::Long) => (3, whole),
        (2, VbaType::Currency) => (6, bits),
        (3, VbaType::Single) => (4, u64::from((f64::from_bits(bits) as f32).to_bits())),
        (3, VbaType::Double) => (5, bits),
        (3, VbaType::Date) => (7, bits),
        (0x79, VbaType::String) => (8, whole),
        _ => return None,
    })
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
        // Already `Variant`s, so a comparison leaves them as they are.
        AstLit::Empty => (0, 0),
        AstLit::Null => (1, 0),
    };
    Ok(variant_constant(ctx, vt, value, compared, arena))
}

fn variant_constant(
    ctx: &LowerCtx,
    vt: u32,
    value: u64,
    compared: bool,
    arena: &mut NodeArena,
) -> NodeRef {
    let temp = temporary(ctx.take_temp(10, false), arena);
    let (low, high) = (value as u32, (value >> 32) as u32);
    let mut node = NodeArena::node(VARIANT_CONSTANT, VARIANT, vt, low, temp.0, high);
    // `Empty` (0) and `Null` (1) are compared as they are.
    if compared && vt > 1 {
        node.w[1] |= TYPED_CONSTANT;
    }
    arena.alloc(node)
}
