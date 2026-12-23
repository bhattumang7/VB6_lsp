//! `LBound` and `UBound`.

use std::sync::OnceLock;

use vb6_sema::frontend::scanner::ScannerContext;

use super::assign::{variable_slot, Slot};
use super::element::emit_array;
use super::stmt::lower_expr_to_bytes_coerced;
use super::*;

/// The type codes of `Integer` and `Long`.
const INTEGER: u16 = 6;
const LONG: u16 = 8;

#[derive(Clone, Copy)]
pub(super) enum Bound {
    Lower,
    Upper,
}

/// Which bound a call of `func` asks for, if it asks for one.
pub(super) fn bound_function(
    ctx: &LowerCtx,
    func: NodeId,
    expr_arena: &ExprArena,
) -> Option<Bound> {
    if !matches!(
        ctx.module.resolutions.get(&func.0),
        Some(NameResolution::Builtin)
    ) {
        return None;
    }
    let ExprNode::NameRef { sym, .. } = expr_arena.get(func) else {
        return None;
    };
    // Keywords are entered before any other name, so each has the same number
    // in every module.
    static NAMES: OnceLock<[Option<u32>; 2]> = OnceLock::new();
    let [lower, upper] = *NAMES.get_or_init(|| {
        let mut scanner = ScannerContext::new(1, 1, 0x0409);
        scanner.intern_keywords();
        ["LBound", "UBound"].map(|name| scanner.intern_ident(name).map(|sym| sym as u32))
    });
    match Some(*sym) {
        name if name == lower => Some(Bound::Lower),
        name if name == upper => Some(Bound::Upper),
        _ => None,
    }
}

/// `LBound(array[, dimension])`: the array, then the dimension as an
/// `Integer` (1 when left out), then the instruction. The result is a `Long`.
///
/// The array is a variable: an array, or a `Variant` holding one.
pub(super) fn lower_bound(
    ctx: &LowerCtx,
    bound: Bound,
    node_id: NodeId,
    args_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    // The expressions around the call are typed from its type.
    if ctx.module.types.get(&node_id.0) != Some(&VbaType::Long) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let ExprNode::ArgList { args } = expr_arena.get(args_id) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let (array, dimension) = match args[..] {
        [array] => (array, None),
        [array, dimension] => (array, Some(dimension)),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let mut code = Code::new();
    push_bounded_array(ctx, array, &mut code)?;
    match dimension {
        Some(dimension) => code.append(&lower_expr_to_bytes_coerced(
            ctx,
            dimension,
            expr_arena,
            Some(INTEGER),
        )?),
        None => code.extend_from_slice(&[0xf4, 0x01]),
    }
    match bound {
        Bound::Lower => code.push(0x4c),
        Bound::Upper => code.extend_from_slice(&[0xfc, 0xcb]),
    }
    let offset = arena.alloc_code(&code);
    Ok(arena.alloc(NodeArena::node(0x7e, LONG, offset, code.len() as u32, 0, 0)))
}

/// Push the array `id` names. A `Variant` is passed by address, and the array
/// it holds is taken from it.
fn push_bounded_array(ctx: &LowerCtx, id: NodeId, out: &mut Code) -> Result<(), LowerErrorKind> {
    // TODO(not implemented): an array or `Variant` that is not a whole
    // variable, such as a record's member, an element or a function's result.
    let resolution = ctx
        .module
        .resolutions
        .get(&id.0)
        .ok_or(LowerErrorKind::UnsupportedNode)?;
    let (slot, ty) = variable_slot(ctx, resolution)?;
    // TODO(not implemented): a variable of a class.
    if ctx.class.is_some() && matches!(slot, Slot::Module(_)) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    match ty {
        VbaType::Array(_) => emit_array(ctx, resolution, out),
        VbaType::Variant => {
            slot.emit_address(ctx, out);
            out.extend_from_slice(&[0xfc, 0x35, 0x49]);
            Ok(())
        }
        _ => Err(LowerErrorKind::UnsupportedType),
    }
}
