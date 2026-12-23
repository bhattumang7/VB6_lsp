//! Assignment to a property of the module's own: a call of its `Property Let`
//! or `Property Set`, whose last argument is the value assigned.

use vb6_sema::frontend::ast::ProcKind;

use super::*;
use super::arguments::build_call_arg;
use super::condition::releasing;
use super::intrinsics::{call_arg_list, emit_call_op, lower_call_owned_string_arg};

/// Lower `target = value`, or `Set target = value` where `set`, if `target`
/// names a property of this module, with or without index arguments. `false`,
/// with nothing emitted, for any other target.
pub(super) fn lower_property_assign(
    ctx: &LowerCtx,
    target_id: NodeId,
    value_id: NodeId,
    set: bool,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<bool, LowerErrorKind> {
    let (name_id, mut args) = match expr_arena.get(target_id) {
        ExprNode::Call { func, args } => (*func, call_arg_list(expr_arena, *args)),
        _ => (target_id, Vec::new()),
    };
    let Some((named, constant)) = ctx
        .module
        .resolutions
        .get(&name_id.0)
        .and_then(|resolution| ctx.procedure(resolution))
    else {
        return Ok(false);
    };
    if !matches!(named.kind, ProcKind::PropGet | ProcKind::PropLet | ProcKind::PropSet) {
        return Ok(false);
    }
    // A property of another module is not implemented.
    if !matches!(constant, Constant::Procedure(_)) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // The name stands for whichever accessor is declared first.
    let wanted = if set { ProcKind::PropSet } else { ProcKind::PropLet };
    let (index, accessor) = ctx
        .module
        .procs
        .iter()
        .enumerate()
        .find(|(_, proc)| proc.sym_id == named.sym_id && proc.kind == wanted)
        .ok_or(LowerErrorKind::UnsupportedNode)?;
    args.push(value_id);
    // An omitted argument and a `ParamArray` are not implemented.
    if args.len() != accessor.params.len()
        || accessor.params.iter().any(|param| param.flags.param_array)
        || args.iter().any(|&a| {
            matches!(expr_arena.get(a), ExprNode::MissingArg | ExprNode::NamedArg { .. })
        })
    {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let value = accessor.params.last().ok_or(LowerErrorKind::UnsupportedNode)?;
    // A value parameter declared `ByRef` receives the address of a copy, as an
    // argument in brackets does. For an object that is not implemented.
    let copied = !value.flags.by_val;
    if copied
        && matches!(
            value.vba_type,
            VbaType::Object | VbaType::UserDefined(_) | VbaType::Array(_)
        )
    {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // `Set` assigns an object reference; converting a reference of another
    // kind is not implemented.
    if set
        && (!matches!(value.vba_type, VbaType::Object | VbaType::Variant)
            || ctx.module.types.get(&value_id.0) != Some(&VbaType::Object))
    {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let callee = Constant::Procedure(index);
    releasing(ctx, out, |out| {
        let runtime = |id: &NodeId| {
            matches!(ctx.module.builtins.get(&id.0), Some(BuiltinCall::RuntimeVariant { .. }))
        };
        if args.iter().any(runtime) {
            if args.len() != 1 {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            return lower_call_owned_string_arg(ctx, accessor, callee, &args, expr_arena, out);
        }
        let mut arg_bytes: u16 = 0;
        let mut pushes: Vec<Code> = Vec::with_capacity(args.len());
        let mut with_temporaries = 0;
        for (i, &arg) in args.iter().enumerate() {
            let before = ctx.temps_taken();
            let force_value = copied && i + 1 == args.len();
            let (code, size) = build_call_arg(ctx, accessor, i, arg, force_value, expr_arena)?;
            with_temporaries += usize::from(ctx.temps_taken() != before);
            arg_bytes += size;
            pushes.push(code);
        }
        // The value is made before the index arguments, so which of them takes
        // which temporary is not implemented where more than one takes any.
        if with_temporaries > 1 {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        for code in pushes.iter().rev() {
            out.append(code);
        }
        emit_call_op(ctx, &[0x0a], callee, arg_bytes, out)
    })?;
    Ok(true)
}
