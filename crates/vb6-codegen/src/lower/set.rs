//! `Set target = source` and the loads of object variables.
//!
//! A source is either borrowed (a variable, `Nothing`), so that the store takes
//! a reference of its own, or owned (a new instance, a conversion to another
//! interface, a returned object), so that the store takes it over.

use vb6_sema::sema::{BoundModule, VbaType};

use super::assign::{variable_slot, Slot};
use super::decl::emit_static_access;
use super::*;
use crate::emit::Emitter;

/// The store context of an object variable in the emitter.
const OBJECT: usize = 0;

/// Where an object variable lives.
enum Place {
    Slot(Slot),
    /// A `Static` local, at this offset of the procedure's static block.
    Static(u16),
}

/// A variable holding an object reference.
pub(super) struct ObjectVariable {
    place: Place,
    /// The class it is declared as; `None` for `As Object`.
    class: Option<u32>,
    /// Declared `As New`: reading it creates the instance when there is none.
    is_new: bool,
}

/// The class of an object type: `Some(None)` for `Object`, `None` for a type
/// that is not a reference.
fn reference_class(module: &BoundModule, ty: &VbaType) -> Option<Option<u32>> {
    match ty {
        VbaType::Object => Some(None),
        VbaType::UserDefined(sym) if module.class_field_info.contains_key(sym) => Some(Some(*sym)),
        _ => None,
    }
}

/// The object variable `node` names; `None` when it is not one.
pub(super) fn object_variable(
    ctx: &LowerCtx,
    node: NodeId,
    expr_arena: &ExprArena,
) -> Result<Option<ObjectVariable>, LowerErrorKind> {
    if !matches!(expr_arena.get(node), ExprNode::NameRef { .. } | ExprNode::MemberAccess { .. }) {
        return Ok(None);
    }
    let Some(resolution) = ctx.module.resolutions.get(&node.0) else {
        return Ok(None);
    };
    let (ty, is_new, static_offset) = match resolution {
        NameResolution::Local { local_idx, .. } => {
            let local = &ctx.proc.locals[*local_idx];
            let offset = local.is_static.then(|| ctx.static_offsets[*local_idx]);
            (ctx.local_type(*local_idx), local.is_new, offset)
        }
        NameResolution::Param { param_idx, .. } => (ctx.param_type(*param_idx), false, None),
        other => match ctx.module_variable(other) {
            Some((var, _)) => (&var.vba_type, var.is_new, None),
            None => return Ok(None),
        },
    };
    let Some(class) = reference_class(ctx.module, ty) else {
        return Ok(None);
    };
    let place = match static_offset {
        Some(offset) => Place::Static(offset),
        None => Place::Slot(variable_slot(ctx, resolution)?.0),
    };
    Ok(Some(ObjectVariable { place, class, is_new }))
}

impl ObjectVariable {
    /// Push the reference, without taking a new one.
    pub(super) fn emit_load(&self, ctx: &LowerCtx, out: &mut Code) -> Result<(), LowerErrorKind> {
        if self.is_new {
            let (Place::Slot(slot), Some(class)) = (&self.place, self.class) else {
                return Err(LowerErrorKind::UnsupportedType);
            };
            slot.emit_address(ctx, out);
            out.push(0x56);
            out.push_constant(Constant::ClassDescriptor(class));
            return Ok(());
        }
        match self.place {
            Place::Static(offset) => emit_static_access(ctx, out, &[0x8a], offset),
            Place::Slot(slot) => {
                let arena = NodeArena::new();
                let mut emitter = Emitter::new(&arena);
                match slot {
                    Slot::Frame(offset) => emitter.emit_typed_load(OBJECT, offset),
                    Slot::ByRef(offset) => emitter.emit_byref_load(OBJECT, offset),
                    Slot::Module(offset) => {
                        emitter.emit_global_load(OBJECT, ctx.module_desc, offset)
                    }
                    Slot::Imported { module, var } => emitter.emit_import_load(
                        OBJECT,
                        Constant::ModuleVariable { module, var_idx: var },
                    ),
                    Slot::Member { .. } | Slot::ImportedMember { .. } | Slot::Static(_) => {
                        unreachable!("an object variable is not a field")
                    }
                }
                out.append(&emitter.into_code());
            }
        }
        Ok(())
    }

    /// Release the old reference and store the one on the stack; `owned` says
    /// the variable takes it over instead of taking one of its own.
    fn emit_store(&self, ctx: &LowerCtx, owned: bool, out: &mut Code) {
        match self.place {
            Place::Static(offset) => {
                let op = [0xfd, if owned { 0x8f } else { 0x88 }];
                emit_static_access(ctx, out, &op, offset);
            }
            Place::Slot(Slot::Frame(offset)) => {
                out.extend_from_slice(if owned { &[0x19] } else { &[0xfc, 0xf8] });
                out.extend_from_slice(&offset.to_le_bytes());
            }
            Place::Slot(Slot::ByRef(offset)) => {
                out.extend_from_slice(&[0xfd, if owned { 0x2f } else { 0x28 }]);
                out.extend_from_slice(&offset.to_le_bytes());
            }
            Place::Slot(Slot::Module(offset)) => {
                out.extend_from_slice(&[0xfd, if owned { 0xef } else { 0xe8 }]);
                out.extend_from_slice(&ctx.module_desc.to_le_bytes());
                out.extend_from_slice(&offset.to_le_bytes());
            }
            Place::Slot(Slot::Imported { module, var }) => {
                out.extend_from_slice(&[0xfd, if owned { 0xbf } else { 0xb8 }]);
                out.push_constant(Constant::ModuleVariable { module, var_idx: var });
            }
            // A `Static` object is `Place::Static`.
            Place::Slot(Slot::Member { .. } | Slot::ImportedMember { .. } | Slot::Static(_)) => {
                unreachable!("an object variable is not a field")
            }
        }
    }
}

/// Convert the reference on the stack to the interface of `class`; the result
/// is owned.
fn emit_cast(class: u32, out: &mut Code) {
    out.push(0x3d);
    out.push_constant(Constant::Interface(class));
}

/// Whether a reference of class `source` needs converting for `target`.
fn needs_cast(target: Option<u32>, source: Option<u32>) -> bool {
    target.is_some() && target != source
}

/// Lower `Set target = source` for an object variable as target. `Ok(false)`
/// when the target or the source has another shape.
pub(super) fn lower_set_variable(
    ctx: &LowerCtx,
    target_id: NodeId,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<bool, LowerErrorKind> {
    let Some(target) = object_variable(ctx, target_id, expr_arena)? else {
        return Ok(false);
    };
    let owned = match expr_arena.get(value_id) {
        ExprNode::Nothing => {
            out.extend_from_slice(&[0xfc, 0x63]);
            if let Some(class) = target.class {
                emit_cast(class, out);
            }
            target.class.is_some()
        }
        ExprNode::New { type_spec } => {
            let ExprNode::UserType { name, child: None } = expr_arena.get(*type_spec) else {
                return Err(LowerErrorKind::UnsupportedNode);
            };
            // Converting a new instance leaves it to be released afterwards,
            // which is not implemented.
            if needs_cast(target.class, Some(*name)) {
                return Err(LowerErrorKind::UnsupportedType);
            }
            out.extend_from_slice(&[0xfd, 0xf4]);
            out.push_constant(Constant::ClassDescriptor(*name));
            true
        }
        _ => {
            if let Some(source) = object_variable(ctx, value_id, expr_arena)? {
                source.emit_load(ctx, out)?;
                match target.class {
                    Some(class) if needs_cast(target.class, source.class) => {
                        emit_cast(class, out);
                        true
                    }
                    _ => false,
                }
            } else if !lower_returned_object(ctx, target.class, value_id, expr_arena, out)? {
                return Ok(false);
            } else {
                true
            }
        }
    };
    target.emit_store(ctx, owned, out);
    Ok(true)
}

/// A call of one of the project's functions as the source of a `Set`.
fn lower_returned_object(
    ctx: &LowerCtx,
    target: Option<u32>,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<bool, LowerErrorKind> {
    let (func, args) = match expr_arena.get(value_id) {
        ExprNode::Call { func, args } => (*func, *args),
        ExprNode::NameRef { .. } | ExprNode::MemberAccess { .. } => (value_id, value_id),
        _ => return Ok(false),
    };
    let Some((proc, _)) =
        ctx.module.resolutions.get(&func.0).and_then(|resolution| ctx.procedure(resolution))
    else {
        return Ok(false);
    };
    let Some(source) = reference_class(ctx.module, &proc.ret_type) else {
        return Err(LowerErrorKind::UnsupportedType);
    };
    // Converting the returned object leaves it to be released afterwards,
    // which is not implemented.
    if needs_cast(target, source) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    // An own `Function` declared of a class hands its object back differently,
    // which is not implemented.
    if super::class::own_function_result(ctx, func).is_some() && proc.ret_type != VbaType::Object {
        return Err(LowerErrorKind::UnsupportedType);
    }
    if !intrinsics::lower_own_function_value(ctx, func, args, expr_arena, out)? {
        intrinsics::lower_call(ctx, func, args, true, expr_arena, out)?;
    }
    Ok(true)
}
