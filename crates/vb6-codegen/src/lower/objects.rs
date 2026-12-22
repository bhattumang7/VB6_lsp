//! Object operators: `Is` and `TypeOf ... Is`.
//!
//! Both take object references as operands and leave a Boolean on the stack.
//! An operand is loaded as a borrowed reference; a Variant operand of `Is` is
//! first converted to its IUnknown pointer, while `TypeOf` checks a Variant in
//! place, through its address.

use crate::constants::{Code, Constant};
use super::set::object_variable;
use super::*;

/// Node tag of a Boolean value.
const BOOLEAN_TAG: u16 = 6;

/// How an operand of an object operator sits on the stack.
enum ObjectOperand {
    /// An interface pointer.
    Reference,
    /// The address of a Variant.
    VariantAddress,
}

/// `lhs Is rhs`: both references, then `fb d2`.
pub(super) fn lower_is(
    ctx: &LowerCtx,
    lhs: NodeId,
    rhs: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let mut bytes = Code::new();
    for operand in [lhs, rhs] {
        if let ObjectOperand::VariantAddress =
            lower_object_operand(ctx, operand, expr_arena, &mut bytes)?
        {
            bytes.extend_from_slice(&[0xfc, 0x71]);
        }
    }
    bytes.extend_from_slice(&[0xfb, 0xd2]);
    Ok(boolean_blob(&bytes, arena))
}

/// `TypeOf expr Is T`: the object, then `fe 8d` (`fc 6f` for a Variant) with
/// the constant-table index of `T`'s interface.
pub(super) fn lower_type_of(
    ctx: &LowerCtx,
    expr: NodeId,
    type_spec: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let mut bytes = Code::new();
    let opcode: [u8; 2] = match lower_object_operand(ctx, expr, expr_arena, &mut bytes)? {
        ObjectOperand::Reference => [0xfe, 0x8d],
        ObjectOperand::VariantAddress => [0xfc, 0x6f],
    };
    // The type is named after the operand has been emitted, so the operand's
    // own constant-table entries come first.
    let interface = match expr_arena.get(type_spec) {
        ExprNode::UserType { name, child: None } => {
            let record = ctx.module.type_decls.iter().any(|d| d.sym_id == *name);
            if record || ctx.module.project_types.contains_key(name) {
                return Err(LowerErrorKind::UnsupportedType);
            }
            Constant::Interface(*name)
        }
        ExprNode::BuiltinType { kind } if VbaType::from_kind(*kind) == VbaType::Object => {
            Constant::ObjectInterface
        }
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    bytes.extend_from_slice(&opcode);
    bytes.push_constant(interface);
    Ok(boolean_blob(&bytes, arena))
}

fn boolean_blob(bytes: &Code, arena: &mut NodeArena) -> NodeRef {
    let off = arena.alloc_code(bytes);
    arena.alloc(NodeArena::node(0x7e, BOOLEAN_TAG, off, bytes.len() as u32, 0, 0))
}

/// Append the load of one object operand.
fn lower_object_operand(
    ctx: &LowerCtx,
    node: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<ObjectOperand, LowerErrorKind> {
    match expr_arena.get(node) {
        ExprNode::Nothing => {
            out.extend_from_slice(&[0xfc, 0x63]);
            Ok(ObjectOperand::Reference)
        }
        ExprNode::NameRef { .. } => lower_object_variable(ctx, node, expr_arena, out),
        _ => Err(LowerErrorKind::UnsupportedNode),
    }
}

fn lower_object_variable(
    ctx: &LowerCtx,
    node: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<ObjectOperand, LowerErrorKind> {
    if let Some(variable) = object_variable(ctx, node, expr_arena)? {
        variable.emit_load(ctx, out)?;
        return Ok(ObjectOperand::Reference);
    }
    let resolution = ctx.module.resolutions.get(&node.0).ok_or(LowerErrorKind::Unresolved)?;
    match resolution {
        // A Variant local is checked in place, through its address.
        NameResolution::Local { local_idx, .. }
            if matches!(ctx.local_type(*local_idx), VbaType::Variant)
                && !ctx.proc.locals[*local_idx].is_static =>
        {
            out.push(0x04);
            out.extend_from_slice(&ctx.local_slot(*local_idx)?.frame_offset.to_le_bytes());
            Ok(ObjectOperand::VariantAddress)
        }
        NameResolution::Local { local_idx, .. }
            if matches!(ctx.local_type(*local_idx), VbaType::Variant) =>
        {
            Err(LowerErrorKind::UnsupportedNode)
        }
        NameResolution::Param { param_idx, .. }
            if matches!(ctx.param_type(*param_idx), VbaType::Variant) =>
        {
            Err(LowerErrorKind::UnsupportedNode)
        }
        NameResolution::Local { .. } | NameResolution::Param { .. } => {
            Err(LowerErrorKind::UnsupportedType)
        }
        other => match ctx.module_variable(other) {
            Some((var, _)) if var.vba_type == VbaType::Variant => Err(LowerErrorKind::UnsupportedNode),
            Some(_) => Err(LowerErrorKind::UnsupportedType),
            None => Err(LowerErrorKind::UnsupportedNode),
        },
    }
}
