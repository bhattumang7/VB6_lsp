//! `For Each` loops over arrays, `Variant`s and objects.
//!
//! The group and the control variable's address are pushed and the loop is
//! entered; `Next` pushes the address again. Which instructions are used
//! depends on what is enumerated and on the type of the control variable.

use vb6_sema::sema::VbaType;
use vb6_syntax::frontend::ast::{ExprArena, ExprNode};
use vb6_syntax::support::arena::NodeId;

use super::assign::{variable_slot, Slot};
use super::stmt::lower_block;
use super::{LoopKind, LoopScope, LowerCtx, LowerErrorKind};
use crate::constants::Code;
use crate::emit::Emitter;
use crate::node::NodeArena;

/// The child nodes of a `For Each` statement.
#[derive(Clone, Copy)]
pub(super) struct ForEachParts {
    pub(super) var_id: NodeId,
    pub(super) collection_id: NodeId,
    pub(super) body_id: NodeId,
}

/// Frame type contexts of the temporaries a loop holds.
const OBJECT: usize = 0;
const LONG: usize = 2;
const VARIANT: usize = 10;

/// The instructions that enter, advance and leave one kind of loop.
#[derive(Clone, Copy)]
struct Instructions {
    enter: usize,
    next: usize,
    leave: usize,
}

const OVER_ARRAY: Instructions = Instructions { enter: 0x376, next: 0x377, leave: 0x2ce };
const VARIANT_OVER_VARIANT: Instructions = Instructions { enter: 0x389, next: 0x38c, leave: 0x2cf };
const VARIANT_OVER_OBJECT: Instructions = Instructions { enter: 0x372, next: 0x373, leave: 0x2cb };
const OBJECT_OVER_GROUP: Instructions = Instructions { enter: 0x374, next: 0x375, leave: 0x2cc };

/// Turn the `Variant` on the stack into an object reference.
const VARIANT_TO_OBJECT: usize = 0x134;

/// The `VarType` of an array element that `For Each` can walk.
fn element_var_type(element: &VbaType) -> Option<u16> {
    Some(match element {
        VbaType::Integer => 2,
        VbaType::Long => 3,
        VbaType::Single => 4,
        VbaType::Double => 5,
        VbaType::Currency => 6,
        VbaType::Date => 7,
        VbaType::String => 8,
        VbaType::Object => 9,
        VbaType::Boolean => 0xb,
        VbaType::Variant => 0xc,
        VbaType::Byte => 0x11,
        _ => return None,
    })
}

/// The slot and type of a plain variable named by `id`.
fn named_variable<'a>(
    ctx: &'a LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<(Slot, &'a VbaType), LowerErrorKind> {
    if !matches!(expr_arena.get(id), ExprNode::NameRef { .. }) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let resolution = ctx.module.resolutions.get(&id.0).ok_or(LowerErrorKind::Unresolved)?;
    variable_slot(ctx, resolution)
}

/// How one loop is built: what is pushed for the group, the instructions, the
/// temporary they name and the word that follows it.
struct Plan {
    group: Code,
    instructions: Instructions,
    temporary: i16,
    element: Option<u16>,
}

fn emitted(build: impl FnOnce(&mut Emitter)) -> Code {
    let arena = NodeArena::new();
    let mut emitter = Emitter::new(&arena);
    build(&mut emitter);
    emitter.into_code()
}

fn plan(
    ctx: &LowerCtx,
    parts: &ForEachParts,
    variable: &VbaType,
    expr_arena: &ExprArena,
) -> Result<Plan, LowerErrorKind> {
    let (group, ty) = named_variable(ctx, parts.collection_id, expr_arena)?;
    if let VbaType::Array(element) = ty {
        if *variable != VbaType::Variant {
            return Err(LowerErrorKind::UnsupportedType);
        }
        let element = element_var_type(element).ok_or(LowerErrorKind::UnsupportedType)?;
        let resolution = ctx
            .module
            .resolutions
            .get(&parts.collection_id.0)
            .ok_or(LowerErrorKind::Unresolved)?;
        // `For Each` cannot walk fixed-length strings.
        if super::element::fixed_string_length(ctx, resolution).is_some() {
            return Err(LowerErrorKind::UnsupportedType);
        }
        let mut code = Code::default();
        super::element::emit_array(ctx, resolution, &mut code)?;
        let mut temps = ctx.temps.borrow_mut();
        temps.hold(LONG);
        let temporary = temps.hold(LONG);
        return Ok(Plan { group: code, instructions: OVER_ARRAY, temporary, element: Some(element) });
    }

    // A `ByRef` `Variant` is first copied through its reference.
    if *ty == VbaType::Variant && matches!(group, Slot::ByRef(_)) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let mut code = Code::default();
    match ty {
        VbaType::Variant => {
            group.emit_value(ctx, VARIANT, &mut code);
            if *variable == VbaType::Object {
                code.append(&emitted(|em| em.emit_opcode(VARIANT_TO_OBJECT)));
            }
        }
        // An object held by a variable is enumerated as it is, with no copy.
        VbaType::Object => group.emit_value(ctx, OBJECT, &mut code),
        _ => return Err(LowerErrorKind::UnsupportedType),
    }

    let mut temps = ctx.temps.borrow_mut();
    let (instructions, temporary) = match (variable, ty) {
        (VbaType::Variant, VbaType::Variant) => {
            temps.hold(OBJECT);
            temps.hold(LONG);
            temps.hold(LONG);
            (VARIANT_OVER_VARIANT, temps.hold(LONG))
        }
        (VbaType::Variant, _) => (VARIANT_OVER_OBJECT, temps.hold(OBJECT)),
        _ => (OBJECT_OVER_GROUP, temps.hold(OBJECT)),
    };
    Ok(Plan { group: code, instructions, temporary, element: None })
}

/// `For Each var In group ... Next`
pub(super) fn lower_for_each(
    ctx: &LowerCtx,
    parts: &ForEachParts,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let (variable, variable_type) = named_variable(ctx, parts.var_id, expr_arena)?;
    if !matches!(variable_type, VbaType::Variant | VbaType::Object) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let Plan { group, instructions, temporary, element } =
        plan(ctx, parts, variable_type, expr_arena)?;
    let step = |opcode: usize| {
        emitted(|em| {
            em.emit_opcode_with_operand(opcode, temporary as u16);
            if let Some(element) = element {
                em.emit_bare_word(element);
            }
        })
    };

    out.append(&group);
    variable.emit_address(ctx, out);
    out.append(&step(instructions.enter));
    let exit_patch = out.len();
    out.extend_from_slice(&[0, 0]);
    let body_start = out.len() as u16;

    let leave = emitted(|em| em.emit_opcode_with_operand(instructions.leave, temporary as u16));
    ctx.loops.borrow_mut().push(LoopScope::new(LoopKind::For, Some(leave)));
    lower_block(ctx, parts.body_id, expr_arena, out)?;

    variable.emit_address(ctx, out);
    out.append(&step(instructions.next));
    out.extend_from_slice(&body_start.to_le_bytes());

    ctx.end_loop(exit_patch, out);
    Ok(())
}
