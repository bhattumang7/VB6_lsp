use crate::constants::{Code, Constant};
use vb6_sema::frontend::ast::ProcKind;
use super::*;
use super::assign::Slot;
use super::variant_operators::{is_computed_value, is_plain_value};
use super::set::object_variable;
use super::omitted::omitted_argument;
use vb6_sema::sema::symbol::BoundParam;
use super::arguments::{
    start_byval_arg, start_call_arg, makes_no_parts, emit_object_temp_store, byref_place, start_declared_string, Conversion, DeclaredConversion, is_declared_string, is_held_string, is_object, is_own_dynamic_array, is_place, named_by,
};
use super::decl::*;
use super::expr::*;

/// Lower an intra-module Sub/Function call: push each argument (ByVal value or
/// ByRef address), then the call opcode and its `<constant-index><arg-bytes>`
/// operands. The constant-table entry names the callee; arg-bytes is the total pushed-argument byte size (a ByRef argument
/// pushes a 4-byte pointer). The opcode follows the callee's result;
/// `is_value` says the result is used, so is not to be discarded.
///
/// A `Variant` result is written to a temporary whose address is pushed after
/// the arguments. A used one is returned for the caller to read and release; a
/// discarded one is released here.
pub(super) fn lower_call(
    ctx: &LowerCtx,
    callee_id: NodeId,
    args_id: NodeId,
    is_value: bool,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<Option<i16>, LowerErrorKind> {
    lower_call_with(ctx, callee_id, args_id, is_value, false, expr_arena, out)
}

/// [`lower_call`]; `force_value` passes a copy of the only argument, for the
/// statement `Foo(x)`.
pub(super) fn lower_call_with(
    ctx: &LowerCtx,
    callee_id: NodeId,
    args_id: NodeId,
    is_value: bool,
    force_value: bool,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<Option<i16>, LowerErrorKind> {
    lower_project_call(ctx, callee_id, args_id, is_value, force_value, false, expr_arena, out)
}

/// The value of a call of one of the class's own `Function`s whose result is
/// not a `Variant`: the call, then the read of the temporary it wrote. `false`,
/// with nothing emitted, for any other call.
pub(super) fn lower_own_function_value(
    ctx: &LowerCtx,
    callee_id: NodeId,
    args_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<bool, LowerErrorKind> {
    if class::own_function_result(ctx, callee_id).is_none_or(|ty| *ty == VbaType::Variant) {
        return Ok(false);
    }
    lower_project_call(ctx, callee_id, args_id, true, false, true, expr_arena, out)?;
    Ok(true)
}

/// An argument between the making of its value and its conversion.
enum Pending<'a> {
    Value(Conversion<'a>),
    Declared(DeclaredConversion<'a>),
    /// Not written: made and converted after all that are.
    Omitted,
}

/// [`lower_call_with`]; `reads_own` is set by a caller that takes the value of
/// an own `Function` from its temporary.
#[allow(clippy::too_many_arguments)]
fn lower_project_call(
    ctx: &LowerCtx,
    callee_id: NodeId,
    args_id: NodeId,
    is_value: bool,
    force_value: bool,
    reads_own: bool,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<Option<i16>, LowerErrorKind> {
    let (proc, callee) = ctx
        .module
        .resolutions
        .get(&callee_id.0)
        .and_then(|resolution| ctx.procedure(resolution))
        .ok_or(LowerErrorKind::UnsupportedNode)?;
    // A `Declare`d external DLL function is collected with the module's
    // procedures, but its calling convention differs and is not implemented.
    // `body == u32::MAX` says there is no body, as for a `Declare`.
    let declared = proc.import.is_some();
    if (!declared && proc.body == u32::MAX) || proc.params.iter().any(|p| p.flags.param_array) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // The parameter names of another module's procedure cannot be read here.
    let own_declaration = matches!(callee, Constant::Procedure(_));
    let callee = match callee {
        Constant::Procedure(proc_idx) if declared => Constant::Declare { module: None, proc_idx },
        Constant::ModuleProcedure { module, proc_idx } if declared => {
            Constant::Declare { module: Some(module), proc_idx }
        }
        other => other,
    };
    let written = written_arguments(
        proc,
        &call_arg_list(expr_arena, args_id),
        own_declaration,
        expr_arena,
    )?;
    let args: Vec<NodeId> = written.iter().map(|&(_, a)| a).collect();
    let result = ResultKind::of(ctx.module, proc)?;
    if declared {
        check_declared_call(proc, result, is_value)?;
    }
    // Of a class's own procedures, calls of a `Sub` and of a `Function` or
    // `Property Get` are implemented. A property read is never discarded.
    let own = ctx.class.is_some() && matches!(callee, Constant::Procedure(_));
    if own
        && !match proc.kind {
            ProcKind::Sub | ProcKind::Function => true,
            ProcKind::PropGet => is_value,
            ProcKind::PropLet | ProcKind::PropSet => false,
        }
    {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // An own `Function` or `Property Get` writes any result through a pointer.
    // A value that is not a `Variant` is read only where the caller asks for it.
    let own_function = own && matches!(proc.kind, ProcKind::Function | ProcKind::PropGet);
    if own_function && is_value && !reads_own && result != Some(ResultKind::Variant) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // A discarded string, object or array has to be released, which is not
    // implemented.
    if !is_value
        && matches!(result, Some(ResultKind::String | ResultKind::Object | ResultKind::Array))
    {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let has_owned_arg = args
        .iter()
        .any(|&a| matches!(ctx.module.builtins.get(&a.0), Some(BuiltinCall::RuntimeVariant { .. })));
    if has_owned_arg {
        // TODO(not implemented): such an argument of a `Declare`.
        if declared || result.is_some() || proc.params.len() != 1 {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        lower_call_owned_string_arg(ctx, proc, callee, &args, expr_arena, out)?;
        return Ok(None);
    }
    // Build each argument's push bytes, then emit them right-to-left in the
    // order of the parameters: VB6 pushes arguments in reverse order. They are
    // built in the order written, with those not written at all last, which is
    // the order their temporaries are placed in.
    // Every argument's value is made before any is converted for the call, and
    // the temporaries are placed in that order.
    let mut arg_bytes: u16 = 0;
    let mut pushes: Vec<Option<Code>> = vec![None; proc.params.len()];
    let unwritten: Vec<usize> = (0..proc.params.len())
        .filter(|i| written.iter().all(|(taken, _)| taken != i))
        .collect();
    let in_order = written
        .iter()
        .map(|&(i, a)| (i, Some(a)))
        .chain(unwritten.into_iter().map(|i| (i, None)));
    // What a `Declare`'s call leaves to be copied back, by parameter.
    let mut copy_backs: Vec<Option<Code>> = vec![None; proc.params.len()];
    let mut last_string = 0;
    let mut started = Vec::with_capacity(proc.params.len());
    for (i, arg) in in_order {
        let supplied = arg.filter(|&a| !matches!(expr_arena.get(a), ExprNode::MissingArg));
        let taken_before = ctx.temps_taken();
        let mut unsplit = false;
        let finish = match supplied {
            Some(arg) if declared && is_declared_string(ctx, proc, i, arg, expr_arena) => {
                // TODO(not implemented): `String` arguments of a `Declare`
                // written in another order than their parameters.
                if i < last_string {
                    return Err(LowerErrorKind::UnsupportedNode);
                }
                last_string = i;
                arg_bytes += 4;
                Pending::Declared(start_declared_string(
                    ctx, proc, i, arg, force_value, expr_arena,
                )?)
            }
            // TODO(not implemented): the default of an omitted `String` of a
            // `Declare`.
            None if declared && proc.params[i].vba_type == VbaType::String => {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            Some(arg) => {
                let argument = start_call_arg(ctx, proc, i, arg, force_value, expr_arena)?;
                arg_bytes += argument.size;
                unsplit = argument.unsplit;
                Pending::Value(argument.finish)
            }
            None => Pending::Omitted,
        };
        started.push((i, finish, unsplit, ctx.temps_taken() - taken_before));
    }
    // How many temporaries each argument's value and conversion took.
    let mut taken = Vec::with_capacity(started.len());
    for (i, pending, unsplit, of_value) in started {
        let taken_before = ctx.temps_taken();
        let code = match pending {
            Pending::Value(finish) => finish()?,
            Pending::Declared(finish) => {
                let string = finish()?;
                copy_backs[i] = string.copy_back;
                string.push
            }
            Pending::Omitted => {
                let (code, size) = omitted_argument(ctx, proc, i, own_declaration, expr_arena)?;
                arg_bytes += size;
                code
            }
        };
        taken.push((unsplit, of_value, ctx.temps_taken() - taken_before));
        pushes[i] = Some(code);
    }
    // TODO(not implemented): where the temporaries of an argument whose value
    // and conversion are not told apart go, among those of other arguments.
    let undecided = taken.iter().enumerate().any(|(at, &(unsplit, of_value, _))| {
        unsplit
            && of_value > 0
            && (taken[..at].iter().any(|&(_, _, converting)| converting > 0)
                || taken[at + 1..].iter().any(|&(_, making, _)| making > 0))
    });
    if undecided {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // The temporary is taken after whatever the arguments needed.
    let result_temp = match result {
        Some(kind) if own_function || kind.by_reference() => {
            let type_ctx = crate::bridge::type_ctx(&proc.ret_type)
                .ok_or(LowerErrorKind::UnsupportedType)?;
            Some(ctx.take_temp(type_ctx, true))
        }
        _ => None,
    };
    // An own procedure takes the pointer to its result as its last parameter,
    // so it is pushed first; a module's procedure takes it as its first.
    if let Some(temp) = result_temp.filter(|_| own_function) {
        Slot::Frame(temp).emit_address(ctx, out);
    }
    for buf in pushes.iter().rev().flatten() {
        out.append(buf);
    }
    if let Some(temp) = result_temp.filter(|_| !own_function) {
        Slot::Frame(temp).emit_address(ctx, out);
        arg_bytes += 4;
    }
    // A discarded result is not taken from the call: it is called like a Sub.
    let opcode = result
        .filter(|_| is_value)
        .map_or(&[0x0a][..], ResultKind::call_opcode);
    emit_call_op(ctx, opcode, callee, arg_bytes, out)?;
    if declared {
        let result = result.filter(|_| is_value);
        finish_declared_call(ctx, proc, result, &copy_backs, out)?;
        return Ok(None);
    }
    match result_temp {
        Some(temp) if result == Some(ResultKind::Variant) && !is_value => {
            emit_variant_temp_free(out, &[temp]);
            Ok(None)
        }
        Some(temp) if result != Some(ResultKind::Variant) => {
            if is_value {
                class::emit_result_read(&proc.ret_type, temp, out)?;
            }
            Ok(None)
        }
        _ => Ok(result_temp),
    }
}

/// Which calls of a `Declare`d procedure are implemented: numbers, `String`s and
/// `As Any` as parameters, and as a result an `Integer`, `Boolean` or `Long` that is used,
/// or one of those or a `Byte` that is discarded.
fn check_declared_call(
    proc: &BoundProc,
    result: Option<ResultKind>,
    is_value: bool,
) -> Result<(), LowerErrorKind> {
    let number = |ty: &VbaType| {
        matches!(
            ty,
            VbaType::Byte
                | VbaType::Boolean
                | VbaType::Integer
                | VbaType::Long
                | VbaType::Single
                | VbaType::Double
                | VbaType::Date
                | VbaType::Currency
                | VbaType::String
        )
    };
    // TODO(not implemented): `Variant`, record, object and array
    // parameters.
    let accepted = |p: &BoundParam| {
        number(&p.vba_type) || (p.vba_type == VbaType::Any && !p.flags.by_val)
    };
    if proc.params.iter().any(|p| p.flags.is_array || !accepted(p)) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // TODO(not implemented): the other result types.
    match result {
        None | Some(ResultKind::Word | ResultKind::Long) => Ok(()),
        Some(ResultKind::Byte) if !is_value => Ok(()),
        _ => Err(LowerErrorKind::UnsupportedNode),
    }
}

/// What follows the call of a `Declare`d procedure: the error code of the DLL
/// is kept for `Err.LastDllError`, then the strings are copied back in the order
/// of their parameters. A result that is used is stored first and read back
/// after all that.
fn finish_declared_call(
    ctx: &LowerCtx,
    proc: &BoundProc,
    result: Option<ResultKind>,
    copy_backs: &[Option<Code>],
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    const KEEP_LAST_DLL_ERROR: u8 = 0x3c;
    let after_call = |out: &mut Code| {
        out.push(KEEP_LAST_DLL_ERROR);
        for copy_back in copy_backs.iter().flatten() {
            out.append(copy_back);
        }
    };
    let Some(_) = result else {
        after_call(out);
        return Ok(());
    };
    let type_ctx = crate::bridge::type_ctx(&proc.ret_type).ok_or(LowerErrorKind::UnsupportedType)?;
    let temp = ctx.take_temp(type_ctx, true);
    Slot::Frame(temp).emit_store(ctx, type_ctx, out);
    after_call(out);
    class::emit_result_read(&proc.ret_type, temp, out)
}

/// Each written argument with the parameter it is for, in the order written: by
/// position, then by name.
fn written_arguments(
    proc: &BoundProc,
    args: &[NodeId],
    names_readable: bool,
    expr_arena: &ExprArena,
) -> Result<Vec<(usize, NodeId)>, LowerErrorKind> {
    let mut written: Vec<(usize, NodeId)> = Vec::with_capacity(args.len());
    let mut named = false;
    for (position, &arg) in args.iter().enumerate() {
        let (param, value) = match expr_arena.get(arg) {
            ExprNode::NamedArg { name, value } if names_readable => {
                named = true;
                let param = proc.params.iter().position(|p| p.sym_id == *name);
                (param, *value)
            }
            ExprNode::NamedArg { .. } => return Err(LowerErrorKind::UnsupportedNode),
            _ if named => return Err(LowerErrorKind::UnsupportedNode),
            _ => ((position < proc.params.len()).then_some(position), arg),
        };
        let param = param
            .filter(|param| written.iter().all(|(taken, _)| taken != param))
            .ok_or(LowerErrorKind::UnsupportedNode)?;
        written.push((param, value));
    }
    Ok(written)
}

/// The argument node ids of an `ArgList` node (empty for any other node).
pub(super) fn call_arg_list(expr_arena: &ExprArena, args_id: NodeId) -> Vec<NodeId> {
    match expr_arena.get(args_id) {
        ExprNode::ArgList { args } => args.clone(),
        _ => Vec::new(),
    }
}

/// Emit a call of a standard module's procedure with its
/// `<constant-index><arg-bytes>` operands, or of a class's own procedure.
pub(super) fn emit_call_op(
    ctx: &LowerCtx,
    opcode: &[u8],
    callee: Constant,
    arg_bytes: u16,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if let (Some(class), &Constant::Procedure(index)) = (ctx.class, &callee) {
        let slot = class.method_slots.get(index).copied().flatten();
        class::emit_own_call(slot.ok_or(LowerErrorKind::Unresolved)?, out);
        return Ok(());
    }
    out.extend_from_slice(opcode);
    out.push_constant(callee);
    out.extend_from_slice(&arg_bytes.to_le_bytes());
    Ok(())
}

/// Lower `expr` through the coercing pipeline (coerced literals, then the
/// assignment-style conversion to `coerce`) and emit it as call-argument bytes.
pub(super) fn emit_coerced_expr_bytes(
    ctx: &LowerCtx,
    expr: NodeId,
    coerce: Option<u16>,
    pushed: Option<&VbaType>,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let mut arena = NodeArena::new();
    let mut root = lower_expr(ctx, expr, expr_arena, &mut arena)?;
    if let Some(tag) = coerce {
        root = coerce_assign_value(ctx, expr, root, tag, &mut arena)?;
    }
    Ok(push_value(&arena, root, pushed))
}

/// The value `root` pushed as an argument of type `pushed`.
pub(super) fn push_value(arena: &NodeArena, root: NodeRef, pushed: Option<&VbaType>) -> Code {
    let mut emitter = Emitter::new(arena);
    // An argument goes on the stack. A floating-point literal is pushed there
    // directly; any other floating-point value is computed on the FPU and then
    // moved, in the parameter's width.
    let pop = match pushed {
        Some(VbaType::Single) => Some(0x37),
        Some(VbaType::Double | VbaType::Date) => Some(0x39),
        _ => None,
    };
    let literal = matches!(arena.get(root).opcode(), 2 | 3);
    emitter.emit_expr(root, if pop.is_some() && literal { 3 } else { 2 });
    let mut code = emitter.into_code();
    if let Some(pop) = pop.filter(|_| !literal) {
        code.push(pop);
    }
    code
}

/// A runtime-string result passed as a ByVal String argument: materialize the
/// runtime into a temp, copy that owned BSTR into a string temp (0xfd 0xfe), pass the
/// string temp, and after the call free the string temp (0x2f) and the runtime result
/// temp (0x35). Only the single-argument Sub-call form is handled.
pub(super) fn lower_call_owned_string_arg(
    ctx: &LowerCtx,
    proc: &BoundProc,
    callee: Constant,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if args.len() != 1 {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let param = &proc.params[0];
    if param.flags.by_val && ctx.module.node_spans.is_by_val(args[0]) {
        ctx.accept_by_val(args[0]);
    }
    if !param.flags.by_val || !matches!(param.vba_type, VbaType::String) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let (result_temp, free) = emit_runtime_string_call(ctx, args[0], expr_arena, out)?;
    out.push(0x04);
    out.extend_from_slice(&result_temp.to_le_bytes());
    let copy_temp = alloc_owned_copy_temp(ctx);
    out.extend_from_slice(&[0xfd, 0xfe]);
    out.extend_from_slice(&copy_temp.to_le_bytes());
    emit_call_op(ctx, &[0x0a], callee, 4, out)?;
    out.push(0x2f);
    out.extend_from_slice(&copy_temp.to_le_bytes());
    emit_variant_temp_free(out, &free);
    Ok(())
}

/// Lower a call to a class member's `Sub`/`Function` through the vtable
/// (`o.Method args` or `r = o.Method(args)`). Per-argument convention:
/// a plain same-type local-variable argument needing no staging pushes its
/// own address (ByRef) or loads its own value directly (ByVal, scalar) — NO
/// copy; anything else (a literal/expression, or any `Object`-typed
/// argument regardless of mode) is materialized into its own pool temp at
/// `class_member_base + <declaration-order stage index>`, staged via `0x59`
/// (scalar) or `fd 9c` (`Object`, refcount-safe). A `Function` in value
/// position (`is_value`) additionally `LdAddr`s a result temp — at
/// `class_member_base + <total staged count>`, i.e. right after every
/// argument's own stage slot — *before* any argument is pushed, and loads
/// the result back *after* the vtable call — via `0x6c` (`Long`), `0x3e`
/// (`String`, a steal-load) or `0x51` (`Object`, a plain pointer read),
/// matching the per-type split used for a class-member Get.
/// Implemented for the types `class_method_param_is_supported` accepts; a
/// `Function` return in value position only for `Long`/`String`/`Object`.
/// Returns the pending String releases, the pending Object releases and the
/// result temp's offset (all empty / `None` when `is_value` is `false`). The
/// result temp offset lets a caller doing its own post-call coercion release
/// the same temp the result was loaded from. The releases are in PARAMETER
/// DECLARATION order and are not emitted here when `is_value` is `true`: they
/// must come after the caller's own store of the loaded result
/// (`call -> result load -> store -> release`). Two or more String temps share
/// one bulk release (`0x32 <byte-len> <offsets...>`) rather than one `0x2f`
/// apiece.
///
/// `object_raw_load` selects the Object-return read-back opcode: `false` is the
/// plain-pointer read `0x51`, for a plain-`Object` consuming target; `true` is
/// the generic 4-byte load `0x6c`, needed when the caller follows with the
/// `0x3d` coercion for a specific-class target. A `Set` target's read-back
/// therefore depends on the target's type, not on whether the source is a Get
/// or a method call.
#[derive(Clone, Copy)]
pub(super) struct ClassCallMode {
    /// The call's result is consumed as a value (a `Function`/`Get`), not discarded.
    pub(super) is_value: bool,
    /// Read an Object result back with the generic 4-byte load instead of the plain-pointer read.
    pub(super) object_raw_load: bool,
    /// The statement's own brackets are around the argument, which therefore
    /// passes a copy.
    pub(super) copy_args: bool,
}

impl ClassCallMode {
    /// A statement-form call whose result is discarded.
    pub(super) const STATEMENT: Self = Self { is_value: false, object_raw_load: false, copy_args: false };
    /// A value-producing call read back with the plain-pointer Object read.
    pub(super) const VALUE: Self = Self { is_value: true, object_raw_load: false, copy_args: false };
    /// A value-producing call read back with the generic 4-byte Object load.
    pub(super) const VALUE_RAW_LOAD: Self = Self { is_value: true, object_raw_load: true, copy_args: false };
}

pub(super) fn lower_class_method_call(
    ctx: &LowerCtx,
    base: NodeId,
    func_access_id: NodeId,
    args_id: NodeId,
    mode: ClassCallMode,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<ClassCallOutcome, LowerErrorKind> {
    let ClassCallMode { is_value, object_raw_load, copy_args } = mode;
    let plan = resolve_class_call(ctx, base, func_access_id, args_id, mode, expr_arena)?;

    // Assign each argument that actually needs a pool temp its own
    // `(type_ctx, index-within-that-context's-bucket)` — a plain-variable
    // argument needing no staging costs no slot. Temps are bucketed per type
    // context, not numbered from one flat pool.
    let by_place: Vec<bool> = plan
        .args
        .iter()
        .zip(&plan.params)
        .map(|(&arg, (ty, by_val))| !copy_args && passes_place(ctx, expr_arena, arg, ty, *by_val))
        .collect();
    let needs_staging: Vec<bool> = plan
        .args
        .iter()
        .zip(&plan.params)
        .zip(&by_place)
        .map(|((&arg, (ty, by_val)), &place)| {
            !place && class_method_arg_needs_staging(ctx.module, arg, ty, *by_val, expr_arena)
        })
        .collect();
    let result_ctx = class_call_result_ctx(&plan, is_value)?;
    let (stage_slot, _buckets, result_slot) =
        bucket_method_call_slots(&plan.params, &needs_staging, result_ctx)?;

    // What the values need is taken first, in parameter order: the computed
    // values, and the addresses whose indices need temporaries.
    let taken_before = ctx.temps_taken();
    let mut values = Vec::with_capacity(plan.args.len());
    let mut places = Vec::with_capacity(plan.args.len());
    // How many temporaries were taken for addresses that also lock an array.
    let mut of_locked = 0;
    for (i, (&arg, (ty, by_val))) in plan.args.iter().zip(&plan.params).enumerate() {
        if *by_val && ctx.module.node_spans.is_by_val(arg) {
            ctx.accept_by_val(arg);
        }
        let computed = !by_place[i]
            && !matches!(ty, VbaType::Array(_) | VbaType::Object)
            && (needs_staging[i] || !is_plain_var_arg(ctx, expr_arena, arg, ty));
        values.push(
            computed
                .then(|| {
                    let tag = conversion_tag(ty);
                    emit_coerced_expr_bytes(ctx, arg, tag, None, expr_arena)
                })
                .transpose()?,
        );
        places.push(if by_place[i] && !makes_no_parts(ctx, arg, expr_arena) {
            let (before, locks) = (ctx.temps_taken(), ctx.listed_locks());
            let address = byref_place(ctx, arg, ty, expr_arena)?;
            if ctx.listed_locks() != locks {
                of_locked += ctx.temps_taken() - before;
            }
            Some(address)
        } else {
            None
        });
    }

    // The temporaries arguments are passed in are then created in parameter
    // order, the result's last. An array element passed by address takes one
    // to lock its array with.
    let mut arg_temps = Vec::with_capacity(plan.args.len());
    for (i, slot) in stage_slot.iter().enumerate() {
        arg_temps.push(slot.map(|(ctx_, _)| ctx.take_temp(ctx_, true)));
        if by_place[i] && places[i].is_none() {
            places[i] = Some(byref_place(ctx, plan.args[i], &plan.params[i].0, expr_arena)?);
        }
    }
    // TODO(not implemented): where the temporaries of a locked element whose
    // indices need some go, among those of other arguments.
    if of_locked > 0 && ctx.temps_taken() - taken_before > of_locked {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let result_temp = result_slot.map(|(ctx_, _)| {
        let off = ctx.take_temp(ctx_, true);
        out.push(0x04);
        out.extend_from_slice(&off.to_le_bytes());
        off
    });
    let mut releases = ClassArgReleases::default();

    // Push each argument, right-to-left (VB6 evaluation order) — matching
    // the intra-module call convention's own push order.
    for i in (0..plan.args.len()).rev() {
        let (ty, by_val) = &plan.params[i];
        let arg = ClassArg {
            node: plan.args[i],
            ty,
            by_val: *by_val,
            needs_staging: needs_staging[i],
            temp: arg_temps[i],
        };
        match (&places[i], values[i].take()) {
            (Some(address), _) => out.append(address),
            (None, Some(value)) => {
                out.append(&value);
                // A `ByVal` value is otherwise pushed as it is.
                if arg.needs_staging {
                    emit_arg_stage_store(&arg, &mut releases, out);
                }
            }
            (None, None) => push_class_arg(ctx, expr_arena, &arg, &mut releases, out)?,
        }
    }

    // The order of unlocking an array and writing an object back is not
    // implemented for a statement that does both.
    if !releases.byref_writebacks.is_empty() && ctx.listed_locks() != 0 {
        return Err(LowerErrorKind::UnsupportedNode);
    }

    emit_class_vtable_call(&plan, out);
    releases.strings.reverse();
    releases.objects.reverse();

    // A `Sub` statement call (no result to store) releases its staged String
    // argument temps immediately — there is nothing else to interleave them
    // with, so emitting here is byte-identical to the caller doing it right
    // after this call returns. A `Function` call in value position (`is_value`)
    // defers release to its caller instead (see the returned `Vec`'s own doc
    // comment above) — the release must come AFTER the caller's store of the
    // loaded-back result, which this function has no way to emit itself.
    //
    // A staged `Object` argument's temp is released via `0x1a <offset>` for a
    // single temp — the same opcode as for a Property Set's staged Object temp —
    // or a bulk `0x29` for two or more (a different opcode from String's `0x32`,
    // same declaration-order convention). For a `Sub` statement (`!is_value`) this
    // is emitted right here, immediately after the call, matching the String
    // release's placement. For a `Function` in value position, the release is
    // deferred to the caller, as the String releases are: the byte order is
    // `call -> result-load -> caller's own store -> release`, and the bulk-release
    // form (`0x29`) and declaration-order convention are the same as in the
    // `!is_value` case, just moved later in the stream.
    if !is_value {
        emit_temp_release_list(&releases.strings, out);
        emit_object_temp_release_list(&releases.objects, out);
    }

    emit_object_byref_writebacks(&releases.byref_writebacks, is_value, out)?;

    if let Some(off) = result_temp {
        emit_class_result_load(plan.ret_type.as_ref(), object_raw_load, off, out)?;
    }
    Ok(if is_value {
        (releases.strings, releases.objects, result_temp)
    } else {
        (Vec::new(), Vec::new(), None)
    })
}

/// What a class-member call leaves for its caller: the deferred String
/// argument temps, the deferred `Object` argument temps, and the result temp.
pub(super) type ClassCallOutcome = (Vec<i16>, Vec<i16>, Option<i16>);

/// A validated class-member call: the object local, the callee's vtable slot,
/// and the declared parameters/arguments/return type.
struct ClassCallPlan {
    obj_offset: i16,
    class_sym: u32,
    method_slot: u16,
    params: Vec<(VbaType, bool)>,
    args: Vec<NodeId>,
    ret_type: Option<VbaType>,
}

/// One argument of a class-member call, with its declared parameter shape and
/// its staging assignment.
struct ClassArg<'a> {
    node: NodeId,
    ty: &'a VbaType,
    by_val: bool,
    needs_staging: bool,
    /// The temporary the argument is staged through.
    temp: Option<i16>,
}

/// Temps awaiting release after a class-member call.
#[derive(Default)]
struct ClassArgReleases {
    /// Staged String arguments' temps, released after the vtable call.
    /// Collected in push order (right-to-left, the last parameter first);
    /// reversed after the push loop back to declaration order, the order they
    /// are released in.
    strings: Vec<i16>,
    /// Staged `Object` arguments' temps — released via `0x1a <offset>` (the
    /// same release opcode as for a Property Set's staged Object temp), one
    /// instruction per temp, or a bulk form for two or more.
    objects: Vec<i16>,
    /// A ByRef `Object` argument sourced from a specific-class-typed `As New`
    /// local: `(temp_off, class_sym, dest_off)` — the temp's FINAL value
    /// (possibly reassigned by the callee through the ByRef parameter) is
    /// written back into the source local after the call, then the temp is
    /// released. Only a single such argument is implemented; two or more in one call
    /// is rejected (the relative release order is not implemented).
    byref_writebacks: Vec<(i16, u32, i16)>,
}

/// Resolve and validate a class-member call's target, arguments and return
/// type, rejecting every shape whose convention is not implemented.
fn resolve_class_call(
    ctx: &LowerCtx,
    base: NodeId,
    func_access_id: NodeId,
    args_id: NodeId,
    mode: ClassCallMode,
    expr_arena: &ExprArena,
) -> Result<ClassCallPlan, LowerErrorKind> {
    let (obj_offset, class_sym) = class_instance_local(ctx, base)?;
    let resolved = ctx
        .module
        .class_member_slots
        .get(&func_access_id.0)
        .ok_or(LowerErrorKind::Unresolved)?;
    let method_slot = resolved.method_slot.ok_or(LowerErrorKind::UnsupportedNode)?;
    let params = resolved.method_params.clone();
    let args: Vec<NodeId> = call_arg_list(expr_arena, args_id)
        .into_iter()
        .map(|arg| named_by(ctx, arg, expr_arena))
        .collect();
    let bracketed_object = args.iter().any(|&arg| {
        let inner = unparenthesized(arg, expr_arena);
        (mode.copy_args || inner != arg) && is_object(ctx, inner)
    });
    if bracketed_object {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    validate_class_call_args(ctx, &params, &args, mode.copy_args, expr_arena)?;
    let ret_type = resolved.method_ret_type.clone();
    if mode.is_value
        && !matches!(
            ret_type,
            Some(VbaType::Long) | Some(VbaType::String) | Some(VbaType::Object) | Some(VbaType::Double)
        )
    {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // A `Function` writes its result through a pointer even when the result is
    // discarded: the temporary for that and its release are not implemented.
    if !mode.is_value && ret_type.is_some() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    Ok(ClassCallPlan { obj_offset, class_sym, method_slot, params, args, ret_type })
}

/// Whether `arg` is a plain local-variable reference of exactly type `ty`.
fn is_plain_var_arg(ctx: &LowerCtx, expr_arena: &ExprArena, arg: NodeId, ty: &VbaType) -> bool {
    matches!(expr_arena.get(arg), ExprNode::NameRef { .. })
        && matches!(ctx.module.resolutions.get(&arg.0), Some(NameResolution::Local { .. }))
        && ctx.module.types.get(&arg.0) == Some(ty)
}

/// Whether the argument is passed as the address of the storage it names, so
/// that the member writes to it. Arrays, objects and records have their own
/// forms.
fn passes_place(
    ctx: &LowerCtx,
    expr_arena: &ExprArena,
    arg: NodeId,
    ty: &VbaType,
    by_val: bool,
) -> bool {
    !by_val
        && !matches!(ty, VbaType::Object | VbaType::Array(_) | VbaType::UserDefined(_))
        && is_place(ctx, arg, expr_arena)
}

/// Gate the argument list of a class-member call to the implemented shapes.
fn validate_class_call_args(
    ctx: &LowerCtx,
    params: &[(VbaType, bool)],
    args: &[NodeId],
    copy_args: bool,
    expr_arena: &ExprArena,
) -> Result<(), LowerErrorKind> {
    // TODO(not implemented): an omitted argument of another class's method
    // needs the parameter's default, which is not carried here. Named
    // arguments are not implemented.
    if args.len() != params.len()
        || args.iter().any(|&a| {
            matches!(expr_arena.get(a), ExprNode::MissingArg | ExprNode::NamedArg { .. })
        })
    {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // The result of an own `Function` passed `ByRef` is not implemented.
    if args.iter().zip(params).any(|(&arg, &(_, by_val))| {
        !by_val && class::is_own_value_call(ctx, unparenthesized(arg, expr_arena), expr_arena)
    }) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    if params.iter().any(|(ty, by_val)| !class_method_param_is_supported(ty, *by_val)) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // TODO(not implemented): a Variant parameter is supported only for a
    // plain same-type variable source (see `class_method_param_is_supported`'s
    // doc comment) — a literal/expression Variant argument's boxing
    // sequence is not implemented.
    for (&arg, (ty, by_val)) in args.iter().zip(params) {
        if matches!(ty, VbaType::Variant)
            && !is_plain_var_arg(ctx, expr_arena, arg, ty)
            && (copy_args || !passes_place(ctx, expr_arena, arg, ty, *by_val))
        {
            return Err(LowerErrorKind::UnsupportedNode);
        }
    }
    // An `Object` parameter takes, by value, the reference an object variable
    // holds, and by reference an `As New` local. In brackets the argument is
    // the value of its default member.
    for (&arg, (ty, by_val)) in args.iter().zip(params) {
        if !matches!(ty, VbaType::Object) {
            continue;
        }
        let implemented = !copy_args
            && match by_val {
                true => object_variable(ctx, arg, expr_arena)?.is_some(),
                false => matches!(plain_object_local(ctx, arg, expr_arena), Some((_, _, true))),
            };
        if !implemented {
            return Err(LowerErrorKind::UnsupportedNode);
        }
    }
    // A `String` parameter takes a string a constant or variable holds; one
    // made or converted for the call is not implemented.
    if args.iter().zip(params).any(|(&arg, (ty, by_val))| {
        matches!(ty, VbaType::String)
            && (copy_args || !passes_place(ctx, expr_arena, arg, ty, *by_val))
            && !is_held_string(ctx, unparenthesized(arg, expr_arena), expr_arena)
    }) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    Ok(())
}

/// The type context of the result temp for a value-position call (`None` for
/// a statement call).
fn class_call_result_ctx(plan: &ClassCallPlan, is_value: bool) -> Result<Option<usize>, LowerErrorKind> {
    if !is_value {
        return Ok(None);
    }
    let ty = plan.ret_type.as_ref().expect("is_value implies a return type (checked above)");
    Ok(Some(crate::bridge::type_ctx(ty).ok_or(LowerErrorKind::UnsupportedType)?))
}

/// Push one class-member call argument that is not a computed scalar value: a
/// plain variable needing no staging, an array, or an object.
fn push_class_arg(
    ctx: &LowerCtx,
    expr_arena: &ExprArena,
    arg: &ClassArg,
    releases: &mut ClassArgReleases,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let is_plain_var = is_plain_var_arg(ctx, expr_arena, arg.node, arg.ty);
    if is_plain_var && !arg.needs_staging {
        return push_plain_var_arg(ctx, arg, out);
    }
    if let VbaType::Array(_) = arg.ty {
        return push_array_arg(ctx, arg, out);
    }
    if matches!(arg.ty, VbaType::Object) {
        return push_object_arg(ctx, expr_arena, arg, releases, out);
    }
    Err(LowerErrorKind::UnsupportedNode)
}

/// A plain same-type local-variable argument needing no staging: ByVal loads
/// its own value directly, ByRef pushes its own address.
fn push_plain_var_arg(
    ctx: &LowerCtx,
    arg: &ClassArg,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let off = arg_var_offset(ctx, arg.node).ok_or(LowerErrorKind::UnsupportedNode)?;
    if arg.by_val {
        push_plain_var_byval(arg, off, out);
    } else {
        push_plain_var_byref(off, out);
    }
    Ok(())
}

/// A `ByVal` variable is loaded by its size; `Variant` has its own form of the
/// 16-byte load (see `emit_sized_value_load`).
fn push_plain_var_byval(arg: &ClassArg, off: i16, out: &mut Code) {
    emit_sized_value_load(static_var_size(arg.ty), off, out);
}

/// A `ByRef` variable is passed as its own address.
fn push_plain_var_byref(off: i16, out: &mut Code) {
    out.push(0x04);
    out.extend_from_slice(&off.to_le_bytes());
}

/// An `Array` parameter's argument (always a plain array variable — VB6 has no
/// array literals) stages the ARRAY VARIABLE'S OWN ADDRESS (`04 <src>`, the
/// same `LdAddr` any ByRef argument's source uses) into its scratch temp via
/// the generic scalar store (`0x59`, not a dedicated array opcode) — no
/// further push follows. ByVal is impossible to write (VB6 has no array
/// literals) and is rejected via `class_method_param_is_supported`.
fn push_array_arg(ctx: &LowerCtx, arg: &ClassArg, out: &mut Code) -> Result<(), LowerErrorKind> {
    // Only a fixed array is passed through a temporary holding its address; a
    // dynamic one is already held as a reference, and passing it to a class
    // member is not implemented.
    if is_own_dynamic_array(ctx, arg.node) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let src_off = arg_var_offset(ctx, arg.node).ok_or(LowerErrorKind::UnsupportedNode)?;
    out.push(0x04);
    out.extend_from_slice(&src_off.to_le_bytes());
    let temp_off = arg.temp.expect("Array args always need staging");
    out.push(0x59);
    out.extend_from_slice(&temp_off.to_le_bytes());
    Ok(())
}

/// The argument of an `Object` parameter. Passed by value, the reference is
/// kept in a temporary that is released after the call.
fn push_object_arg(
    ctx: &LowerCtx,
    expr_arena: &ExprArena,
    arg: &ClassArg,
    releases: &mut ClassArgReleases,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if !arg.by_val {
        return match push_lazy_object_arg(ctx, expr_arena, arg, releases, out) {
            true => Ok(()),
            false => Err(LowerErrorKind::UnsupportedNode),
        };
    }
    let variable =
        object_variable(ctx, arg.node, expr_arena)?.ok_or(LowerErrorKind::UnsupportedNode)?;
    let temp = arg.temp.expect("Object args always need staging");
    variable.emit_load(ctx, out)?;
    emit_object_temp_store(temp, out);
    releases.objects.push(temp);
    Ok(())
}

/// A `ByRef Object` parameter whose argument is a specific-class-typed
/// `As New` local (`Dim y As New Class1`) reads it as `Set o = y` does: `04 <src>`
/// (its address) then `56 <create-idx>` (construct if `Nothing`). Returns whether
/// the argument was of that shape (and so has been fully pushed).
fn push_lazy_object_arg(
    ctx: &LowerCtx,
    expr_arena: &ExprArena,
    arg: &ClassArg,
    releases: &mut ClassArgReleases,
    out: &mut Code,
) -> bool {
    let Some((src_class, src_off, true)) = plain_object_local(ctx, arg.node, expr_arena) else {
        return false;
    };
    out.push(0x04);
    out.extend_from_slice(&src_off.to_le_bytes());
    out.push(0x56);
    out.push_constant(Constant::ClassDescriptor(src_class));
    let temp_off = arg.temp.expect("Object args always need staging");
    // The fetched value is stored (`fc f8`, which adds a reference) into the
    // temp, and the temp's address is the argument. The callee can reassign
    // through a `ByRef` parameter, so the temp's final value is written back into
    // the source local after the call rather than simply released.
    out.extend_from_slice(&[0xfc, 0xf8]);
    out.extend_from_slice(&temp_off.to_le_bytes());
    out.push(0x04);
    out.extend_from_slice(&temp_off.to_le_bytes());
    releases.byref_writebacks.push((temp_off, src_class, src_off));
    true
}

/// Store a computed argument value into its staging temp, by type.
fn emit_arg_stage_store(
    arg: &ClassArg,
    releases: &mut ClassArgReleases,
    out: &mut Code,
) {
    let temp_off = arg.temp.expect("needs_staging implies a temporary");
    match arg.ty {
        // A staged String argument is copied into the temp the way a Property Let
        // stages a String (`lower_class_field_store`'s `is_string` branch): the value
        // is copy-stored (`0x43`, taking ownership of the BSTR) and the temp's own
        // address (`0x04`) is what is pushed as the argument — not a staged value like
        // every other type. The temp is released after the call (`0x2f`).
        VbaType::String => {
            out.push(0x43);
            out.extend_from_slice(&temp_off.to_le_bytes());
            out.push(0x04);
            out.extend_from_slice(&temp_off.to_le_bytes());
            releases.strings.push(temp_off);
        }
        // A staged Double argument uses the same floating-point store as a Property
        // Let's Double staging (`lower_class_field_store`'s `is_double` branch,
        // `0xfd 0xc9`) and, like that branch, pushes no separate address afterward
        // (unlike `String`'s explicit `0x04` follow-up push).
        VbaType::Double => {
            out.extend_from_slice(&[0xfd, 0xc9]);
            out.extend_from_slice(&temp_off.to_le_bytes());
        }
        _ => {
            out.push(0x59);
            out.extend_from_slice(&temp_off.to_le_bytes());
        }
    }
}

/// Emit the vtable call itself: the object's address, the class create
/// constant, the method slot, and the member-type-descriptor operand.
fn emit_class_vtable_call(plan: &ClassCallPlan, out: &mut Code) {
    out.push(0x04);
    out.extend_from_slice(&(plan.obj_offset as u16).to_le_bytes());
    out.push(0x24);
    out.push_constant(Constant::ClassDescriptor(plan.class_sym));
    out.push(0x0d);
    out.extend_from_slice(&plan.method_slot.to_le_bytes());
    // The second operand names the callee's interface.
    out.push_constant(Constant::Interface(plan.class_sym));
}

/// A ByRef Object argument sourced from a specific-class-typed `As New`
/// local writes the temp's (possibly callee-reassigned) final value back
/// into the source local: `6c <temp>` (plain 4-byte load), `3d
/// <type-idx>` (check against the source's declared class — the same opcode
/// as for `Set o = Nothing`), `19 <dest>` (move-store into the source
/// local), then `1a <temp>` (release the temp) — a different release point
/// from the ByVal case (after the write-back, not immediately after the call).
/// Implemented for a single such argument in statement position.
fn emit_object_byref_writebacks(
    writebacks: &[(i16, u32, i16)],
    is_value: bool,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if writebacks.is_empty() {
        return Ok(());
    }
    if is_value || writebacks.len() > 1 {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let (temp_off, class_sym, dest_off) = writebacks[0];
    out.push(0x6c);
    out.extend_from_slice(&temp_off.to_le_bytes());
    // The cast names the argument's class, not the callee's.
    out.push(0x3d);
    out.push_constant(Constant::Interface(class_sym));
    out.push(0x19);
    out.extend_from_slice(&dest_off.to_le_bytes());
    out.push(0x1a);
    out.extend_from_slice(&temp_off.to_le_bytes());
    Ok(())
}

/// Load a value-position call's result back from its result temp. The
/// read-back opcode follows the same per-type split as a class-member Get
/// (`ClassFieldRef::is_string`/`is_object`): `String` steals the temp's BSTR
/// pointer (`0x3e`, no separate release — the temp is left zeroed) and
/// `Object` reads a plain 4-byte pointer (`0x51`); every other supported
/// return type (`Long`'s `0x6c`, `Double`'s `0x6f`) uses the ordinary
/// `RT_LOAD_BY_CTX`-style load.
fn emit_class_result_load(
    ret_type: Option<&VbaType>,
    object_raw_load: bool,
    off: i16,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let load_op = match ret_type {
        Some(VbaType::String) => 0x3e,
        Some(VbaType::Object) if object_raw_load => 0x6c,
        Some(VbaType::Object) => 0x51,
        Some(ty) => {
            let load_ctx = crate::bridge::load_store_ctx(ty).ok_or(LowerErrorKind::UnsupportedType)?;
            let op = *crate::tables::RT_LOAD_BY_CTX.get(load_ctx).ok_or(LowerErrorKind::UnsupportedType)?;
            if op == 0 {
                return Err(LowerErrorKind::UnsupportedType);
            }
            op
        }
        None => return Err(LowerErrorKind::UnsupportedNode),
    };
    out.push(load_op);
    out.extend_from_slice(&off.to_le_bytes());
    Ok(())
}

/// Release a set of scratch temps: nothing for an empty list, a single
/// `0x2f <offset>` for exactly one, or one bulk `0x32 <byte-len> <offsets…>`
/// for two or more — the same convention as multi-temp concat cleanup
/// (`lower_concat`'s own release code).
pub(super) fn emit_temp_release_list(temps: &[i16], out: &mut Code) {
    emit_release_list(temps, 0x2f, 0x32, out);
}

/// Emit a temp release: nothing for an empty list, `single_op <offset>` for
/// exactly one temp, or `bulk_op <byte-len> <offsets…>` for two or more.
fn emit_release_list(temps: &[i16], single_op: u8, bulk_op: u8, out: &mut Code) {
    match temps.len() {
        0 => {}
        1 => {
            out.push(single_op);
            out.extend_from_slice(&temps[0].to_le_bytes());
        }
        n => {
            out.push(bulk_op);
            out.extend_from_slice(&((n * 2) as u16).to_le_bytes());
            for t in temps {
                out.extend_from_slice(&t.to_le_bytes());
            }
        }
    }
}

/// Release a set of staged `Object` argument temps: nothing for an empty
/// list, a single `0x1a <offset>` for exactly one, or one bulk `0x29
/// <byte-len> <offsets…>` for two or more — a different opcode from
/// `emit_temp_release_list`'s String-oriented `0x2f`/`0x32` (same operand
/// shape, dedicated opcode).
pub(super) fn emit_object_temp_release_list(temps: &[i16], out: &mut Code) {
    emit_release_list(temps, 0x1a, 0x29, out);
}

/// Emit a String-returning runtime-library call, producing its result into a hidden
/// 16-byte temp: the sequence `<args> 04<result> 0a<ref> <arg-bytes>`. Allocates the
/// call's temps and emits; see [`emit_runtime_string_call_at`] for the pre-reserved form.
pub(super) fn emit_runtime_string_call(
    ctx: &LowerCtx,
    call_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(i16, Vec<i16>), LowerErrorKind> {
    emit_runtime_string_call_at(ctx, call_id, None, expr_arena, out)
}

/// Emit a String-returning runtime call, using the temporaries already taken for
/// it (see [`reserve_runtime_temps`]) or taking them after those the arguments
/// themselves need. Leaves nothing on the stack. Returns
/// `(result_temp, variant_temps_to_free)` — the owned variant temps (any
/// Missing-variant temps and the result temp), in allocation order.
pub(super) fn emit_runtime_string_call_at(
    ctx: &LowerCtx,
    call_id: NodeId,
    reserved: Option<&[i16]>,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(i16, Vec<i16>), LowerErrorKind> {
    let sig = match ctx.module.builtins.get(&call_id.0) {
        Some(BuiltinCall::RuntimeVariant { args }) => args.clone(),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let arg_values = runtime_argument_values(ctx, call_id, &sig, expr_arena)?;
    let temps = match reserved {
        Some(temps) => temps.to_vec(),
        None => reserve_runtime_temps(ctx, &sig),
    };
    let (&result_temp, argument_temps) = temps.split_last().ok_or(LowerErrorKind::UnsupportedNode)?;
    let (arg_bytes, mut free) =
        push_runtime_arguments(&sig, arg_values, argument_temps, out)?;
    out.push(0x04);
    out.extend_from_slice(&result_temp.to_le_bytes());
    out.push(0x0a);
    out.push_constant(runtime_callee_of(expr_arena, call_id)?);
    out.extend_from_slice(&(arg_bytes + 4).to_le_bytes());
    free.push(result_temp);
    Ok((result_temp, free))
}

/// Emit a call of a runtime function written with `$`, which leaves the string
/// it returns on the stack. Returns the `Variant` temporaries the statement
/// releases when it is done.
pub(super) fn emit_runtime_dollar_call(
    ctx: &LowerCtx,
    call_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<Vec<i16>, LowerErrorKind> {
    let sig = match ctx.module.builtins.get(&call_id.0) {
        Some(BuiltinCall::RuntimeString { args }) => args.clone(),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let arg_values = runtime_argument_values(ctx, call_id, &sig, expr_arena)?;
    let temps = reserve_argument_temps(ctx, &sig);
    let (arg_bytes, free) = push_runtime_arguments(&sig, arg_values, &temps, out)?;
    out.push(0x0b);
    out.push_constant(runtime_callee_of(expr_arena, call_id)?);
    out.extend_from_slice(&arg_bytes.to_le_bytes());
    Ok(free)
}

fn runtime_callee_of(expr_arena: &ExprArena, call_id: NodeId) -> Result<Constant, LowerErrorKind> {
    match expr_arena.get(call_id) {
        ExprNode::Call { func, .. } => runtime_callee(expr_arena, *func),
        _ => Err(LowerErrorKind::UnsupportedNode),
    }
}

/// One argument of a runtime call, evaluated: the bytes that push it by value,
/// or the variable a boxed argument refers to.
enum RuntimeValue {
    ByValue(Code),
    Variable { offset: i16, vartype: u8 },
}

/// Every argument is evaluated before any of them is converted for the call.
fn runtime_argument_values(
    ctx: &LowerCtx,
    call_id: NodeId,
    sig: &[RuntimeArg],
    expr_arena: &ExprArena,
) -> Result<Vec<RuntimeValue>, LowerErrorKind> {
    let ExprNode::Call { args, .. } = expr_arena.get(call_id) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let ExprNode::ArgList { args: arg_ids } = expr_arena.get(*args) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let supplied = sig.iter().filter(|a| !matches!(a, RuntimeArg::MissingVariant));
    if arg_ids.len() != supplied.clone().count() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let mut values: Vec<(Option<Conversion>, Option<RuntimeValue>)> =
        Vec::with_capacity(arg_ids.len());
    for (mode, &arg) in supplied.zip(arg_ids) {
        let value = match mode {
            RuntimeArg::ByVal(ty) => {
                // A string that is made or converted for the call, and a value
                // made from one, is passed as to a procedure's `ByVal`
                // parameter.
                let is_string = *ty == VbaType::String;
                if is_computed_value(ctx, arg, expr_arena)
                    || (is_string
                        && (ctx.module.types.get(&arg.0) != Some(&VbaType::String)
                            || !is_plain_value(ctx, arg, expr_arena)))
                {
                    let inner = unparenthesized(arg, expr_arena);
                    let finish =
                        start_byval_arg(ctx, inner, ty, false, inner != arg, expr_arena)?;
                    values.push((Some(finish), None));
                    continue;
                }
                let mut a = NodeArena::new();
                let mut root = lower_expr(ctx, arg, expr_arena, &mut a)?;
                if let Some(tag) = conversion_tag(ty).filter(|_| !is_string) {
                    root = coerce_assign_value(ctx, arg, root, tag, &mut a)?;
                }
                let mut emitter = Emitter::new(&a);
                emitter.emit_expr(root, 2);
                RuntimeValue::ByValue(emitter.into_code())
            }
            RuntimeArg::Boxed | RuntimeArg::MissingVariant => {
                let offset =
                    arg_var_offset(ctx, arg).ok_or(LowerErrorKind::UnsupportedNode)?;
                let ty = ctx.module.types.get(&arg.0).ok_or(LowerErrorKind::UnsupportedNode)?;
                let vartype = vba_type_to_vartype(ty).ok_or(LowerErrorKind::UnsupportedType)?;
                RuntimeValue::Variable { offset, vartype }
            }
        };
        values.push((None, Some(value)));
    }
    values
        .into_iter()
        .map(|(conversion, value)| match (conversion, value) {
            (Some(finish), _) => Ok(RuntimeValue::ByValue(finish()?)),
            (None, Some(value)) => Ok(value),
            (None, None) => Err(LowerErrorKind::UnsupportedNode),
        })
        .collect()
}

/// Push the arguments of a runtime call, last first. Returns the number of
/// bytes pushed and the temporaries the statement releases.
fn push_runtime_arguments(
    sig: &[RuntimeArg],
    values: Vec<RuntimeValue>,
    temps: &[i16],
    out: &mut Code,
) -> Result<(u16, Vec<i16>), LowerErrorKind> {
    let mut values = values.into_iter();
    let mut temps = temps.iter().copied();
    let mut next_temp = || temps.next().ok_or(LowerErrorKind::UnsupportedNode);
    let mut pushes: Vec<Code> = Vec::with_capacity(sig.len());
    let mut arg_bytes: u16 = 0;
    let mut free = Vec::new();
    for mode in sig {
        let mut p = Code::new();
        if let RuntimeArg::MissingVariant = mode {
            next_temp()?;
            let temp = next_temp()?;
            free.push(temp);
            p.push(0x27);
            p.extend_from_slice(&temp.to_le_bytes());
            arg_bytes += 4;
        } else {
            match (mode, values.next()) {
                (RuntimeArg::ByVal(ty), Some(RuntimeValue::ByValue(code))) => {
                    p.append(&code);
                    arg_bytes += call_arg_bytes(ty);
                }
                (RuntimeArg::Boxed, Some(RuntimeValue::Variable { offset, vartype })) => {
                    let temp = next_temp()?;
                    p.push(0x04);
                    p.extend_from_slice(&offset.to_le_bytes());
                    p.push(0x4d);
                    p.extend_from_slice(&temp.to_le_bytes());
                    p.extend_from_slice(&[vartype, 0x40]);
                    arg_bytes += 4;
                }
                _ => return Err(LowerErrorKind::UnsupportedNode),
            }
        }
        pushes.push(p);
    }
    for p in pushes.iter().rev() {
        out.append(p);
    }
    Ok((arg_bytes, free))
}

/// Lower `r = Len(<runtime-string call>)` into a Long target: produce the runtime result
/// into a hidden temp, take its length with the release-aware Len opcode
/// (`0xfb 0xeb <scratch>` then `0xfc 0x22`), store the Long, and free the result
/// temp. The Len scratch temp is not freed.
pub(super) fn lower_owned_len(
    ctx: &LowerCtx,
    target: Slot,
    len_node: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let args_id = match expr_arena.get(len_node) {
        ExprNode::Call { args, .. } => *args,
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let arg = single_index(args_id, expr_arena).ok_or(LowerErrorKind::UnsupportedNode)?;
    let (result_temp, free) = emit_runtime_string_call(ctx, arg, expr_arena, out)?;
    out.push(0x04);
    out.extend_from_slice(&result_temp.to_le_bytes());
    let scratch = ctx.take_temp(10, false);
    out.extend_from_slice(&[0xfb, 0xeb]);
    out.extend_from_slice(&scratch.to_le_bytes());
    out.extend_from_slice(&[0xfc, 0x22]);
    target.emit_store(ctx, 2, out);
    emit_variant_temp_free(out, &free);
    Ok(())
}

