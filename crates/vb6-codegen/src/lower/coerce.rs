//! Conversion of a value to the type of the place that receives it.
//!
//! A value is computed in its own type and then converted; the conversion is an
//! instruction of its own even for a constant. Only a few constants change type
//! where they stand.

use super::*;
use super::expr::{resolve_class_field, unparenthesized};
use super::decl::member_access_base_is_class;

/// The node tag of a type as a conversion sees it. `Boolean` shares the loads and
/// stores of `Integer` but converts differently, so it keeps its own tag here.
pub(super) fn conversion_tag(ty: &VbaType) -> Option<u16> {
    match ty {
        VbaType::Boolean => Some(BOOLEAN),
        other => vba_type_to_node_tag(other),
    }
}

const BOOLEAN: u16 = 3;
const BYTE: u16 = 5;
const INTEGER: u16 = 6;
const LONG: u16 = 8;
const SINGLE: u16 = 10;
const DOUBLE: u16 = 11;
const DATE: u16 = 12;
const CURRENCY: u16 = 13;
const VARIANT: u16 = 15;
const STRING: u16 = 16;
const OBJECT: u16 = 22;

/// Convert the value `root` of the expression `value_id` to the type `target`
/// tags, as an assignment to a destination of that type does.
pub(super) fn coerce_assign_value(
    ctx: &LowerCtx,
    value_id: NodeId,
    root: NodeRef,
    target: u16,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let source = ctx
        .module
        .types
        .get(&value_id.0)
        .and_then(conversion_tag)
        .ok_or(LowerErrorKind::UnsupportedType)?;
    convert(source, root, target, arena)
}

/// Convert the value `root`, of the type `source` tags, to the type `target` tags.
pub(super) fn convert(
    source: u16,
    root: NodeRef,
    target: u16,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    if source == target {
        return Ok(root);
    }
    let raw = *arena.get(root);
    // Whole numbers, 8-byte values, floating values and pooled strings.
    let constant = matches!(raw.opcode(), 1..=3 | 0x79);
    match (source, target) {
        // There is no conversion from or to an object reference.
        (OBJECT, _) | (_, OBJECT) => Err(LowerErrorKind::UnsupportedType),
        // A value becomes a Variant in a temporary of its own, which this
        // conversion does not provide.
        (_, VARIANT) => Err(LowerErrorKind::UnsupportedNode),
        // `Byte` and `Integer` take a `Boolean` as it is.
        (BOOLEAN, BYTE | INTEGER) => Ok(root),
        (INTEGER, LONG) if raw.opcode() == 1 => {
            Ok(arena.alloc(NodeArena::node(1, LONG, raw.w[4], 0, 0, 0)))
        }
        (BYTE | INTEGER | LONG, BOOLEAN) if raw.opcode() == 1 => {
            let value: u32 = if raw.w[4] == 0 { 0 } else { u32::MAX };
            Ok(arena.alloc(NodeArena::node(1, BOOLEAN, value, 0, 0, 0)))
        }
        // A date constant is its serial number.
        (DATE, DOUBLE) if constant => {
            Ok(arena.alloc(NodeArena::node(3, DOUBLE, raw.w[4], raw.w[5], 0, 0)))
        }
        // The floating types, `Date` among them, share one representation.
        (DATE, DOUBLE) => Ok(root),
        (DOUBLE | DATE, SINGLE) | (SINGLE, DOUBLE) => Ok(root),
        // A date is made from a string or a Variant directly, and from anything
        // else by way of a floating value.
        (STRING | VARIANT, DATE) => Ok(conversion(source, root, DATE, arena)),
        (SINGLE | DOUBLE, DATE) => Ok(conversion(source, root, DATE, arena)),
        (_, DATE) => {
            let floating = conversion(source, root, DOUBLE, arena);
            Ok(conversion(DOUBLE, floating, DATE, arena))
        }
        // A `Byte` is made from a date by way of `Integer`, whose low byte the
        // store takes.
        (DATE, BYTE) => Ok(conversion(DATE, root, INTEGER, arena)),
        (
            BOOLEAN | BYTE | INTEGER | LONG | SINGLE | DOUBLE | DATE | CURRENCY | VARIANT | STRING,
            BOOLEAN | BYTE | INTEGER | LONG | SINGLE | DOUBLE | CURRENCY | STRING,
        ) => Ok(conversion(source, root, target, arena)),
        _ => Err(LowerErrorKind::UnsupportedType),
    }
}

/// The conversion node 0x78: target type in the node, the operand in word 4 and
/// the operand's type in word 5.
pub(super) fn conversion(source: u16, root: NodeRef, target: u16, arena: &mut NodeArena) -> NodeRef {
    arena.alloc(NodeArena::node(0x78, target, root.0, u32::from(source), 0, 0))
}

/// Whether the floating value `root` of the expression `id` has just been
/// produced, by an operator or a procedure, and so may be held more precisely
/// than its type. A variable, an element, a field, a constant or the result of a
/// conversion already has the precision of its type.
pub(super) fn computed_float(
    ctx: &LowerCtx,
    id: NodeId,
    root: NodeRef,
    expr_arena: &ExprArena,
    arena: &NodeArena,
) -> Result<bool, LowerErrorKind> {
    Ok(match arena.get(root).opcode() {
        // Arithmetic, `^`, negation, `Abs`, `Int` and `Fix`.
        0x16..=0x19 | 0x1a | 7 | 0x7d => true,
        // A call.
        0x7e => {
            let value = unparenthesized(id, expr_arena);
            match ctx.module.builtins.get(&value.0) {
                // A library function's result is computed, like any call's.
                Some(BuiltinCall::RuntimeNumeric { .. }) => true,
                Some(_) => return Err(LowerErrorKind::UnsupportedNode),
                None => match expr_arena.get(value) {
                    // A class's public variable is read through a call too.
                    ExprNode::MemberAccess { base, .. }
                        if member_access_base_is_class(ctx.module, *base)
                            && ctx.module.class_member_slots.contains_key(&value.0) =>
                    {
                        resolve_class_field(ctx, *base, value)?.is_property
                    }
                    _ => true,
                },
            }
        }
        _ => false,
    })
}

/// The value `root` of the expression `id`, of the floating type `source` tags,
/// as an operand of a comparison or `Case` test made at the precision `class`
/// (`Single` or `Double`) tags. A computed value is brought to that precision, as
/// is a value of the other floating type. A `Date` value is a `Double` as it
/// stands unless it was computed.
#[allow(clippy::too_many_arguments)]
pub(super) fn compared_float(
    ctx: &LowerCtx,
    id: NodeId,
    root: NodeRef,
    source: u16,
    class: u16,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let constant = matches!(arena.get(root).opcode(), 1..=3);
    if (source, class) == (DATE, DOUBLE) && constant {
        return convert(source, root, class, arena);
    }
    let other_type = source != class && (source, class) != (DATE, DOUBLE);
    if other_type || computed_float(ctx, id, root, expr_arena, arena)? {
        Ok(conversion(source, root, class, arena))
    } else {
        Ok(root)
    }
}

/// Whether `tag` is `Single`, `Double` or `Date`, which share one representation.
pub(super) fn is_floating(tag: u16) -> bool {
    matches!(tag, SINGLE | DOUBLE | DATE)
}

/// Whether `tag` is a type comparisons are made in at a chosen precision.
pub(super) fn has_precision(tag: u16) -> bool {
    matches!(tag, SINGLE | DOUBLE)
}
