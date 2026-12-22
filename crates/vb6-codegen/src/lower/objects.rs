//! Object operators: `Is` and `TypeOf ... Is`.
//!
//! Both take object references as operands and leave a Boolean on the stack.
//! An operand is loaded as a borrowed reference; a Variant operand of `Is` is
//! first converted to its IUnknown pointer, while `TypeOf` checks a Variant in
//! place, through its address.

use crate::constants::{Code, Constant};
use super::decl::plain_object_local;
use super::expr::lower_expr_to_node_bytes;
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
) -> Result<NodeRef, LowerError> {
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
) -> Result<NodeRef, LowerError> {
    let mut bytes = Code::new();
    let opcode: [u8; 2] = match lower_object_operand(ctx, expr, expr_arena, &mut bytes)? {
        ObjectOperand::Reference => [0xfe, 0x8d],
        ObjectOperand::VariantAddress => [0xfc, 0x6f],
    };
    // The type is named after the operand has been emitted, so the operand's
    // own constant-table entries come first.
    let interface = match expr_arena.get(type_spec) {
        ExprNode::UserType { name, child: None } => {
            if ctx.module.type_decls.iter().any(|d| d.sym_id == *name) {
                return Err(LowerError::UnsupportedType);
            }
            Constant::Interface(*name)
        }
        ExprNode::BuiltinType { kind } if VbaType::from_kind(*kind) == VbaType::Object => {
            Constant::ObjectInterface
        }
        _ => return Err(LowerError::UnsupportedNode),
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
) -> Result<ObjectOperand, LowerError> {
    match expr_arena.get(node) {
        ExprNode::Nothing => {
            out.extend_from_slice(&[0xfc, 0x63]);
            Ok(ObjectOperand::Reference)
        }
        ExprNode::NameRef { .. } => lower_object_variable(ctx, node, expr_arena, out),
        _ => Err(LowerError::UnsupportedNode),
    }
}

fn lower_object_variable(
    ctx: &LowerCtx,
    node: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<ObjectOperand, LowerError> {
    // A class-typed local: `As New` creates the instance on first use.
    if let Some((class, offset, is_new)) = plain_object_local(ctx, node, expr_arena) {
        if is_new {
            
            out.push(0x04);
            out.extend_from_slice(&offset.to_le_bytes());
            out.push(0x56);
            out.push_constant(Constant::ClassDescriptor(class));
        } else {
            out.push(0x6c);
            out.extend_from_slice(&offset.to_le_bytes());
        }
        return Ok(ObjectOperand::Reference);
    }
    let resolution = ctx.module.resolutions.get(&node.0).ok_or(LowerError::Unresolved)?;
    let (ty, is_plain_local) = match resolution {
        NameResolution::Local { local_idx, .. } => {
            let local = &ctx.proc.locals[*local_idx];
            (ctx.local_type(*local_idx), !local.is_static && !local.is_new)
        }
        NameResolution::Param { param_idx, .. } => (ctx.param_type(*param_idx), false),
        other => match ctx.module_variable(other) {
            Some((var, _)) => (&var.vba_type, false),
            None => return Err(LowerError::UnsupportedNode),
        },
    };
    match ty {
        VbaType::Object => {
            out.append(&lower_expr_to_node_bytes(ctx, node)?);
            Ok(ObjectOperand::Reference)
        }
        VbaType::Variant => match resolution {
            NameResolution::Local { local_idx, .. } if is_plain_local => {
                out.push(0x04);
                out.extend_from_slice(&ctx.local_slots[*local_idx].frame_offset.to_le_bytes());
                Ok(ObjectOperand::VariantAddress)
            }
            _ => Err(LowerError::UnsupportedNode),
        },
        _ => Err(LowerError::UnsupportedType),
    }
}
