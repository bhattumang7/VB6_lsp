//! Conversion of a value to the type of the place that receives it.
//!
//! A value is computed in its own type and then converted; the conversion is an
//! instruction of its own even for a constant. Only a few constants change type
//! where they stand.

use super::*;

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
