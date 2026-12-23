use crate::constants::{Code, Constant};
use super::*;
use super::assign::{join_parts, Slot};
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
    let (proc, callee) = ctx
        .module
        .resolutions
        .get(&callee_id.0)
        .and_then(|resolution| ctx.procedure(resolution))
        .ok_or(LowerErrorKind::UnsupportedNode)?;
    // A `Declare`d external DLL function is collected with the module's
    // procedures, but its calling convention differs and is not implemented.
    // `body == u32::MAX` is the "no body" marker of a Declare.
    if proc.body == u32::MAX || proc.params.iter().any(|p| p.flags.param_array) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let args = call_arg_list(expr_arena, args_id);
    // TODO(not implemented): an omitted Optional argument must push the
    // parameter's default value, which needs the default-value expression
    // carried on the bound parameter — this is a SEMA-LAYER gap (no such
    // field exists on `BoundParam` anywhere in this codebase yet), not
    // something this lowering pass alone can close. Gate any call whose
    // argument count doesn't match the parameter count rather than emit a
    // short argument list.
    if args.len() != proc.params.len() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let result = ResultKind::of(ctx.module, proc)?;
    // A discarded string, object or array has to be released, which is not
    // implemented.
    if !is_value
        && matches!(result, Some(ResultKind::String | ResultKind::Object | ResultKind::Array))
    {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let has_owned_arg = args
        .iter()
        .any(|&a| matches!(ctx.module.builtins.get(&a.0), Some(BuiltinCall::RuntimeString { .. })));
    if has_owned_arg {
        if result.is_some() {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        lower_call_owned_string_arg(ctx, proc, callee, &args, expr_arena, out)?;
        return Ok(None);
    }
    // Build each argument's push bytes (matched to its parameter by position),
    // then emit them right-to-left — VB6 pushes arguments in reverse order.
    let mut arg_bytes: u16 = 0;
    let mut pushes: Vec<Code> = Vec::with_capacity(args.len());
    for (i, &arg) in args.iter().enumerate() {
        let (buf, size) = build_call_arg(ctx, proc, i, arg, expr_arena)?;
        arg_bytes += size;
        pushes.push(buf);
    }
    for buf in pushes.iter().rev() {
        out.append(buf);
    }
    // Taken after whatever the arguments needed.
    let result_temp = result.filter(|kind| kind.by_reference()).map(|_| ctx.take_temp(10, true));
    if let Some(temp) = result_temp {
        Slot::Frame(temp).emit_address(ctx, out);
        arg_bytes += 4;
    }
    // A discarded result is not taken from the call: it is called like a Sub.
    let opcode = result
        .filter(|_| is_value)
        .map_or(&[0x0a][..], ResultKind::call_opcode);
    emit_call_op(opcode, callee, arg_bytes, out);
    if let (false, Some(temp)) = (is_value, result_temp) {
        emit_variant_temp_free(out, &[temp]);
        return Ok(None);
    }
    Ok(result_temp)
}

/// The argument node ids of an `ArgList` node (empty for any other node).
fn call_arg_list(expr_arena: &ExprArena, args_id: NodeId) -> Vec<NodeId> {
    match expr_arena.get(args_id) {
        ExprNode::ArgList { args } => args.clone(),
        _ => Vec::new(),
    }
}

/// Emit a call of a standard module's procedure with its
/// `<constant-index><arg-bytes>` operands.
fn emit_call_op(opcode: &[u8], callee: Constant, arg_bytes: u16, out: &mut Code) {
    out.extend_from_slice(opcode);
    out.push_constant(callee);
    out.extend_from_slice(&arg_bytes.to_le_bytes());
}

/// Lower `expr` through the coercing pipeline (coerced literals, then the
/// assignment-style conversion to `coerce`) and emit it as call-argument bytes.
fn emit_coerced_expr_bytes(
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
    let mut emitter = Emitter::new(&arena);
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
    Ok(code)
}

/// A runtime-string result passed as a ByVal String argument: materialize the
/// runtime into a temp, copy that owned BSTR into a string temp (0xfd 0xfe), pass the
/// string temp, and after the call free the string temp (0x2f) and the runtime result
/// temp (0x35). Only the single-argument Sub-call form is handled.
fn lower_call_owned_string_arg(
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
    if !param.flags.by_val || !matches!(param.vba_type, VbaType::String) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let (result_temp, free) = emit_runtime_string_call(ctx, args[0], expr_arena, out)?;
    out.push(0x04);
    out.extend_from_slice(&result_temp.to_le_bytes());
    let copy_temp = alloc_owned_copy_temp(ctx);
    out.extend_from_slice(&[0xfd, 0xfe]);
    out.extend_from_slice(&copy_temp.to_le_bytes());
    emit_call_op(&[0x0a], callee, 4, out);
    out.push(0x2f);
    out.extend_from_slice(&copy_temp.to_le_bytes());
    emit_variant_temp_free(out, &free);
    Ok(())
}

/// The push bytes of argument `i` of an intra-module call, and the number of
/// argument bytes it contributes (a ByRef argument pushes a 4-byte pointer).
fn build_call_arg(
    ctx: &LowerCtx,
    proc: &BoundProc,
    i: usize,
    arg: NodeId,
    expr_arena: &ExprArena,
) -> Result<(Code, u16), LowerErrorKind> {
    let param = proc.params.get(i);
    let by_ref = param.map(|p| !p.flags.by_val).unwrap_or(false);
    if by_ref {
        // A variable of another type is passed through a converted copy or
        // wrapper, as is a fixed-length string: neither is implemented.
        if param.map(|p| &p.vba_type) != ctx.module.types.get(&arg.0)
            || super::file_io::fixed_length(ctx, arg).is_some()
        {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        // ByRef: push the argument variable's address.
        let off = arg_var_offset(ctx, arg).ok_or(LowerErrorKind::UnsupportedNode)?;
        let mut buf = Code::new();
        buf.push(0x04);
        buf.extend_from_slice(&off.to_le_bytes());
        return Ok((buf, 4));
    }
    let pty = param.map(|p| p.vba_type.clone());
    // TODO(not implemented): UDT (`UserDefined`) and `Array` ByVal are NOT
    // a fixed-size value load — a UDT's size depends on its fields, and an
    // Array is a SAFEARRAY descriptor, neither of which `static_var_size`
    // models (it falls back to `4`, which is wrong for both). Reject explicitly
    // here rather than let that fallback produce a wrong `6c <offset>` load.
    if matches!(pty, Some(VbaType::Variant) | Some(VbaType::UserDefined(_)) | Some(VbaType::Array(_))) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let buf = build_byval_call_arg(ctx, arg, pty.as_ref(), expr_arena)?;
    Ok((buf, pty.as_ref().map(call_arg_bytes).unwrap_or(4)))
}

/// ByVal. A same-typed local-variable argument (no conversion) is pushed
/// with a *size-based* value load (load N bytes), not the type-specific
/// load: 1→0xfc 0xe0, 2→0x6b, 4→0x6c, 8→0x6d. An argument needing a
/// conversion is loaded as its own type and converted (the store-style
/// coercion). A Variant ByVal argument needs the variant-copy path.
fn build_byval_call_arg(
    ctx: &LowerCtx,
    arg: NodeId,
    pty: Option<&VbaType>,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let same_type = matches!(expr_arena.get(arg), ExprNode::NameRef { .. })
        && pty == ctx.module.types.get(&arg.0);
    let off = arg_var_offset(ctx, arg);
    if let (true, Some(off), Some(ty)) = (same_type, off, pty) {
        let mut buf = Code::new();
        emit_sized_value_load(static_var_size(ty), off, &mut buf);
        return Ok(buf);
    }
    let coerce = pty.and_then(conversion_tag);
    emit_coerced_expr_bytes(ctx, arg, coerce, pty, expr_arena)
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
}

impl ClassCallMode {
    /// A statement-form call whose result is discarded.
    pub(super) const STATEMENT: Self = Self { is_value: false, object_raw_load: false };
    /// A value-producing call read back with the plain-pointer Object read.
    pub(super) const VALUE: Self = Self { is_value: true, object_raw_load: false };
    /// A value-producing call read back with the generic 4-byte Object load.
    pub(super) const VALUE_RAW_LOAD: Self = Self { is_value: true, object_raw_load: true };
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
    let ClassCallMode { is_value, object_raw_load } = mode;
    let plan = resolve_class_call(ctx, base, func_access_id, args_id, is_value, expr_arena)?;

    // Assign each argument that actually needs a pool temp its own
    // `(type_ctx, index-within-that-context's-bucket)` — a plain-variable
    // argument needing no staging costs no slot. Temps are bucketed per type
    // context, not numbered from one flat pool.
    let needs_staging: Vec<bool> = plan
        .args
        .iter()
        .zip(&plan.params)
        .map(|(&arg, (ty, by_val))| {
            class_method_arg_needs_staging(ctx.module, arg, ty, *by_val, expr_arena)
        })
        .collect();
    let result_ctx = class_call_result_ctx(&plan, is_value)?;
    let (stage_slot, _buckets, result_slot) =
        bucket_method_call_slots(&plan.params, &needs_staging, result_ctx)?;

    // The temporaries are created in parameter order, the result's last.
    let arg_temps: Vec<Option<i16>> =
        stage_slot.iter().map(|slot| slot.map(|(ctx_, _)| ctx.take_temp(ctx_, true))).collect();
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
        push_class_arg(ctx, expr_arena, &arg, &mut releases, out)?;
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
    is_value: bool,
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
    let args = call_arg_list(expr_arena, args_id);
    validate_class_call_args(ctx, &params, &args, expr_arena)?;
    let ret_type = resolved.method_ret_type.clone();
    if is_value
        && !matches!(
            ret_type,
            Some(VbaType::Long) | Some(VbaType::String) | Some(VbaType::Object) | Some(VbaType::Double)
        )
    {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // A `Function` writes its result through a pointer even when the result is
    // discarded: the temporary for that and its release are not implemented.
    if !is_value && ret_type.is_some() {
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

/// Gate the argument list of a class-member call to the implemented shapes.
fn validate_class_call_args(
    ctx: &LowerCtx,
    params: &[(VbaType, bool)],
    args: &[NodeId],
    expr_arena: &ExprArena,
) -> Result<(), LowerErrorKind> {
    // TODO(not implemented): same Optional gap as `lower_call` — an omitted
    // argument needs the parameter's default-value expression, which does
    // not exist on `BoundParam` yet (a sema-layer prerequisite, not
    // something this function can add on its own). Reject any arg-count
    // mismatch rather than guess a short/padded argument list.
    if args.len() != params.len() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    if params.iter().any(|(ty, by_val)| !class_method_param_is_supported(ty, *by_val)) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // TODO(not implemented): a Variant parameter is supported only for a
    // plain same-type variable source (see `class_method_param_is_supported`'s
    // doc comment) — a literal/expression Variant argument's boxing
    // sequence is not implemented.
    for (&arg, (ty, _)) in args.iter().zip(params) {
        if matches!(ty, VbaType::Variant) && !is_plain_var_arg(ctx, expr_arena, arg, ty) {
            return Err(LowerErrorKind::UnsupportedNode);
        }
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

/// Push one class-member call argument. Several distinct shapes: a plain-
/// variable source needing no staging needs no `lower_expr` call; an `Array`
/// or specific-class `Object` source has dedicated sequences; any other
/// source computes its value, then stages it when it needs a pool temp (a
/// non-addressable ByVal-scalar source pushes its value directly, no staging
/// at all — a ByVal literal costs neither a variable's own offset nor a pool
/// temp).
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
    if matches!(arg.ty, VbaType::Object)
        && push_lazy_object_arg(ctx, expr_arena, arg, releases, out)
    {
        return Ok(());
    }
    let coerce = conversion_tag(arg.ty);
    out.extend(emit_coerced_expr_bytes(ctx, arg.node, coerce, None, expr_arena)?);

    if !arg.needs_staging {
        // ByVal, non-addressable source, scalar type: push the computed
        // value directly — no staging.
        return Ok(());
    }
    emit_arg_stage_store(arg, releases, out);
    Ok(())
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
    let src_off = arg_var_offset(ctx, arg.node).ok_or(LowerErrorKind::UnsupportedNode)?;
    out.push(0x04);
    out.extend_from_slice(&src_off.to_le_bytes());
    let temp_off = arg.temp.expect("Array args always need staging");
    out.push(0x59);
    out.extend_from_slice(&temp_off.to_le_bytes());
    Ok(())
}

/// An `Object`-typed parameter whose argument is a specific-class-typed
/// `As New` local (`Dim y As New Class1`, passed where the parameter itself is
/// declared plain `Object`) reads via the same lazy-fetch sequence as
/// `Set o = otherObjLocal`: `04 <src>` (LdAddr) then
/// `56 <create-idx>` (construct-if-null, already-owned push) — not the
/// generic `lower_expr_coerced` pipeline, which has no notion of coercing a
/// `UserDefined`-typed variable into an `Object`-tagged node and would error
/// `UnsupportedType`. Returns whether the argument was of that shape (and so
/// has been fully pushed).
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
    if arg.by_val {
        // The loaded value feeds the same `fd 9c` staging store as any other
        // ByVal Object argument — only the value computation differs, not the
        // consumer. Released afterward (`0x1a`, tracked in `objects`).
        out.extend_from_slice(&[0xfd, 0x9c]);
        out.extend_from_slice(&temp_off.to_le_bytes());
        releases.objects.push(temp_off);
    } else {
        // ByRef is a different shape: the lazy-fetched value is move-stored
        // (`fc f8`, which adds a reference — the same store as for `Set o = otherObjLocal`) into
        // the temp, and the temp's address (not a staged value) is what is pushed as
        // the argument. The callee can reassign through a ByRef parameter, so the
        // temp's final value is written back into the source local after the call
        // (`byref_writebacks`, emitted post-call) rather than simply released.
        out.extend_from_slice(&[0xfc, 0xf8]);
        out.extend_from_slice(&temp_off.to_le_bytes());
        out.push(0x04);
        out.extend_from_slice(&temp_off.to_le_bytes());
        releases.byref_writebacks.push((temp_off, src_class, src_off));
    }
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
        // No release afterward: unlike the `As New`-class-typed-source
        // lazy-fetch shape, a plain `Object`-typed variable's staged value
        // needs no post-call cleanup.
        VbaType::Object => {
            out.extend_from_slice(&[0xfd, 0x9c]);
            out.extend_from_slice(&temp_off.to_le_bytes());
        }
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
        Some(BuiltinCall::RuntimeString { args }) => args.clone(),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let args_id = match expr_arena.get(call_id) {
        ExprNode::Call { args, .. } => *args,
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let arg_ids: Vec<NodeId> = match expr_arena.get(args_id) {
        ExprNode::ArgList { args } => args.clone(),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let supplied = sig
        .iter()
        .filter(|a| !matches!(a, RuntimeArg::MissingVariant))
        .count();
    if arg_ids.len() != supplied {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // Every argument is evaluated before any of them is converted for the call.
    let mut arg_values: Vec<Code> = Vec::with_capacity(arg_ids.len());
    for (mode, &arg) in sig.iter().filter(|a| !matches!(a, RuntimeArg::MissingVariant)).zip(&arg_ids) {
        let mut value = Code::new();
        if let RuntimeArg::ByVal(ty) = mode {
            let mut a = NodeArena::new();
            let mut root = lower_expr(ctx, arg, expr_arena, &mut a)?;
            if let Some(tag) = conversion_tag(ty) {
                root = coerce_assign_value(ctx, arg, root, tag, &mut a)?;
            }
            let mut em = Emitter::new(&a);
            em.emit_expr(root, 2);
            value.append(&em.into_code());
        }
        arg_values.push(value);
    }
    let temps = match reserved {
        Some(temps) => temps.to_vec(),
        None => reserve_runtime_temps(ctx, &sig),
    };
    let result_temp = *temps.last().ok_or(LowerErrorKind::UnsupportedNode)?;

    let mut pushes: Vec<Code> = Vec::with_capacity(sig.len());
    let mut arg_bytes: u16 = 0;
    let mut slot_k = 0usize;
    let mut arg_cursor = 0usize;
    let mut missing_temps: Vec<i16> = Vec::new();
    for mode in sig.iter() {
        let mut p = Code::new();
        match mode {
            RuntimeArg::ByVal(ty) => {
                p.append(&arg_values[arg_cursor]);
                arg_cursor += 1;
                arg_bytes += call_arg_bytes(ty);
            }
            RuntimeArg::Boxed => {
                let arg = arg_ids[arg_cursor];
                arg_cursor += 1;
                let temp = temps[slot_k];
                slot_k += 1;
                let src = arg_var_offset(ctx, arg).ok_or(LowerErrorKind::UnsupportedNode)?;
                let arg_ty = ctx.module.types.get(&arg.0).ok_or(LowerErrorKind::UnsupportedNode)?;
                let vt = vba_type_to_vartype(arg_ty).ok_or(LowerErrorKind::UnsupportedType)?;
                p.push(0x04);
                p.extend_from_slice(&src.to_le_bytes());
                p.push(0x4d);
                p.extend_from_slice(&temp.to_le_bytes());
                p.extend_from_slice(&[vt, 0x40]);
                arg_bytes += 4;
            }
            RuntimeArg::MissingVariant => {
                slot_k += 1;
                let temp = temps[slot_k];
                slot_k += 1;
                missing_temps.push(temp);
                p.push(0x27);
                p.extend_from_slice(&temp.to_le_bytes());
                arg_bytes += 4;
            }
        }
        pushes.push(p);
    }
    for p in pushes.iter().rev() {
        out.append(p);
    }
    out.push(0x04);
    out.extend_from_slice(&result_temp.to_le_bytes());
    let func = match expr_arena.get(call_id) {
        ExprNode::Call { func, .. } => *func,
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    out.push(0x0a);
    out.push_constant(runtime_callee(expr_arena, func)?);
    out.extend_from_slice(&(arg_bytes + 4).to_le_bytes());
    let mut free = missing_temps;
    free.push(result_temp);
    Ok((result_temp, free))
}

/// Materialize one operand of an owned-temp concat as a BSTR address on the stack.
/// `runtime_base` is the pre-reserved temp base for a runtime operand (`None` for a plain
/// operand). A runtime-string result is produced into its temp then `04<temp>` (the
/// owned variant temps are appended to `runtime_owned`); a plain String variable is
/// value-loaded and copied into a fresh temp (`6c<var> 46<temp>`); a string literal
/// loads into a fresh temp (`3a<temp> <ref>`). The copy/literal temps are not owned.
pub(super) fn materialize_owned_concat_operand(
    ctx: &LowerCtx,
    op: NodeId,
    reserved: Option<&[i16]>,
    expr_arena: &ExprArena,
    out: &mut Code,
    runtime_owned: &mut Vec<i16>,
) -> Result<(), LowerErrorKind> {
    if let Some(temps) = reserved {
        let (result_temp, free) = emit_runtime_string_call_at(ctx, op, Some(temps), expr_arena, out)?;
        runtime_owned.extend(free);
        out.push(0x04);
        out.extend_from_slice(&result_temp.to_le_bytes());
        return Ok(());
    }
    match expr_arena.get(op) {
        ExprNode::Literal { lit: AstLit::Str(s) } => {
            let temp = ctx.take_temp(10, false);
            out.push(0x3a);
            out.extend_from_slice(&temp.to_le_bytes());
            out.push_constant(Constant::Str(s.to_string()));
            Ok(())
        }
        ExprNode::NameRef { .. }
            if matches!(ctx.module.types.get(&op.0), Some(VbaType::String)) =>
        {
            let off = arg_var_offset(ctx, op).ok_or(LowerErrorKind::UnsupportedNode)?;
            let temp = ctx.take_temp(10, false);
            out.push(0x6c);
            out.extend_from_slice(&off.to_le_bytes());
            out.push(0x46);
            out.extend_from_slice(&temp.to_le_bytes());
            Ok(())
        }
        _ => Err(LowerErrorKind::UnsupportedNode),
    }
}

/// Lower an owned-temp concatenation assignment `s = <chain>` where at least one
/// operand is a runtime-string result. The compiler reserves every runtime operand's
/// temps first (in source order), then the materialization/concat temps. Each
/// operand is materialized to a BSTR address (left-to-right); adjacent pairs
/// concatenate with `0xfb 0xef <temp>` (the result address stays on the stack and
/// chains). Finally the result is loaded (0x60), moved into the target (0x31), and
/// all owned temps (runtime results first, then concat results) freed.
pub(super) fn lower_owned_concat(
    ctx: &LowerCtx,
    target: Slot,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let mut ops = Vec::new();
    flatten_concat(value_id, expr_arena, &mut ops);
    // The first join has to make a `Variant`, as every later one then does; a
    // join inside an operand is not implemented here.
    let runtime = |op: &NodeId| {
        matches!(ctx.module.builtins.get(&op.0), Some(BuiltinCall::RuntimeString { .. }))
    };
    if ops.len() < 2
        || !ops[..2].iter().any(runtime)
        || ops.iter().any(|&op| join_parts(ctx, op, expr_arena).is_some())
    {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // Reserve each runtime operand's temps up front, in source order.
    let runtime_temps: Vec<Option<Vec<i16>>> = ops
        .iter()
        .map(|&op| match ctx.module.builtins.get(&op.0) {
            Some(BuiltinCall::RuntimeString { args }) => Some(reserve_runtime_temps(ctx, args)),
            _ => None,
        })
        .collect();

    let mut runtime_owned: Vec<i16> = Vec::new();
    let mut concat_owned: Vec<i16> = Vec::new();
    materialize_owned_concat_operand(ctx, ops[0], runtime_temps[0].as_deref(), expr_arena, out, &mut runtime_owned)?;
    for (i, &op) in ops.iter().enumerate().skip(1) {
        materialize_owned_concat_operand(ctx, op, runtime_temps[i].as_deref(), expr_arena, out, &mut runtime_owned)?;
        let result = ctx.take_temp(10, true);
        concat_owned.push(result);
        out.extend_from_slice(&[0xfb, 0xef]);
        out.extend_from_slice(&result.to_le_bytes());
    }
    out.push(0x60);
    target.emit_store(ctx, 9, out);
    // Owned temps to free: the runtime result/Missing temps (allocation order) then the
    // concat result temps (allocation order).
    runtime_owned.append(&mut concat_owned);
    emit_variant_temp_free(out, &runtime_owned);
    Ok(())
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

/// Lower `r = (<a> CMP <b>)` where at least one operand is a runtime-string result.
/// Operands are materialized to BSTR addresses (runtime temps reserved first); the
/// owned marker `0x5d` follows the non-owned operand (none if both are owned); then
/// the compare-into-temp opcode (`0xfb <op> <temp>`) and finalize (`0x55`). The
/// Integer result is stored; only the runtime result temps are freed.
pub(super) fn lower_owned_compare(
    ctx: &LowerCtx,
    target: Slot,
    node: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let (op, lhs, rhs) = match expr_arena.get(node) {
        ExprNode::BinOp { op, lhs, rhs } => (*op, *lhs, *rhs),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let cmp = owned_string_compare_op(op).ok_or(LowerErrorKind::UnsupportedNode)?;
    let ops = [lhs, rhs];
    let runtime_temps: Vec<Option<Vec<i16>>> = ops
        .iter()
        .map(|&o| match ctx.module.builtins.get(&o.0) {
            Some(BuiltinCall::RuntimeString { args }) => Some(reserve_runtime_temps(ctx, args)),
            _ => None,
        })
        .collect();
    let mut runtime_owned: Vec<i16> = Vec::new();
    for (i, &op_id) in ops.iter().enumerate() {
        materialize_owned_concat_operand(ctx, op_id, runtime_temps[i].as_deref(), expr_arena, out, &mut runtime_owned)?;
        // The owned marker follows the non-owned (plain) operand's materialization.
        if runtime_temps[i].is_none() {
            out.push(0x5d);
        }
    }
    let cmp_temp = ctx.take_temp(10, false);
    // The text form of a comparison follows the binary one by two.
    out.extend_from_slice(&[0xfb, if ctx.compares_text() { cmp + 2 } else { cmp }]);
    out.extend_from_slice(&cmp_temp.to_le_bytes());
    out.push(0x55);
    target.emit_store(ctx, 1, out);
    emit_variant_temp_free(out, &runtime_owned);
    Ok(())
}
