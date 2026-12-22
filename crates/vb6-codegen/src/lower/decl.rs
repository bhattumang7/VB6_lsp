use crate::constants::Code;
use super::*;
use super::assign::variable_slot;
use super::file_io::{fixed_length};
use super::expr::*;
use super::stmt::*;


/// Flatten a left-associative `&` concatenation chain into its operands in order
/// (`a & b & c` → `[a, b, c]`).
pub(super) fn flatten_concat(node_id: NodeId, expr_arena: &ExprArena, out: &mut Vec<NodeId>) {
    if let ExprNode::BinOp { op: BinOpKind::Cat, lhs, rhs } = expr_arena.get(node_id) {
        flatten_concat(*lhs, expr_arena, out);
        out.push(*rhs);
    } else {
        out.push(node_id);
    }
}

/// Count the hidden string temps needed for concat chains: a chain of N operands
/// materializes its N-2 intermediate results to temps (for BSTR cleanup).
/// Allocate the next concat temp slot, emit a store-keep (0x23) of the top-of-stack
/// BSTR into it, and return its frame offset (recorded for later release).
pub(super) fn alloc_concat_temp(ctx: &LowerCtx, out: &mut Code) -> i16 {
    let t_off = ctx.take_temp(5, true);
    out.push(0x23);
    out.extend_from_slice(&t_off.to_le_bytes());
    t_off
}

/// Emit one concatenation operand's value bytes: a fixed-length string loads its
/// inline buffer length-aware (LdAddr + 0x33<len>); a non-String operand loads and
/// converts to String (the numeric→String conversion); a plain String operand or
/// literal loads directly.
pub(super) fn emit_concat_operand(
    ctx: &LowerCtx,
    op_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    match ctx.module.types.get(&op_id.0) {
        Some(VbaType::String) => {
            if let Some(len) = fixed_length(ctx, op_id) {
                let resolution =
                    ctx.module.resolutions.get(&op_id.0).ok_or(LowerErrorKind::Unresolved)?;
                variable_slot(ctx, resolution)?.0.emit_address(ctx, out);
                out.push(0x33);
                out.extend_from_slice(&len.to_le_bytes());
                return Ok(());
            }
            out.append(&lower_expr_to_bytes(ctx, op_id, expr_arena)?);
            Ok(())
        }
        Some(ty) => {
            // Numeric operand: load it, then convert to String (e.g. Long → 0xfb 0xfe).
            let src_tag = i32::from(conversion_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?);
            let mut arena = NodeArena::new();
            let root = lower_expr(ctx, op_id, expr_arena, &mut arena)?;
            let mut emitter = Emitter::new(&arena);
            emitter.emit_expr(root, 2);
            emitter.emit_conversion(0x10, src_tag);
            out.append(&emitter.into_code());
            Ok(())
        }
        None => {
            out.append(&lower_expr_to_bytes(ctx, op_id, expr_arena)?);
            Ok(())
        }
    }
}

/// Whether a concat operand materializes a *fresh* BSTR temp that needs tracking
/// for cleanup: any non-String operand (it is converted to a string) and any
/// fixed-length-string operand (its inline buffer is copied into a BSTR). A plain
/// variable-length String operand and a string literal are not fresh.
pub(super) fn concat_operand_is_fresh(module: &BoundModule, proc: &BoundProc, op_id: NodeId) -> bool {
    match module.types.get(&op_id.0) {
        Some(VbaType::String) => {
            match module.resolutions.get(&op_id.0) {
                Some(NameResolution::Local { local_idx, .. }) => {
                    proc.locals[*local_idx].fixed_string_len.is_some()
                }
                Some(NameResolution::ModuleVar(idx)) => {
                    module.module_vars[*idx].fixed_string_len.is_some()
                }
                _ => false,
            }
        }
        Some(_) => true,
        None => false,
    }
}

/// Number of concat temps for one concatenation: one per fresh operand plus one
/// per intermediate result (every concat but the last keeps its accumulator).
pub(super) fn concat_chain_temps(module: &BoundModule, proc: &BoundProc, ops: &[NodeId]) -> usize {
    let fresh = ops.iter().filter(|&&o| concat_operand_is_fresh(module, proc, o)).count();
    fresh + ops.len().saturating_sub(2)
}

/// Allocate the next 4-byte owned-string call-argument copy temp.
pub(super) fn alloc_owned_copy_temp(ctx: &LowerCtx) -> i16 {
    ctx.take_temp(5, true)
}

/// True if `base` (a `MemberAccess`'s qualifier) resolves to a local whose
/// type is a known external class (`Dim o As New ClassName`) rather than a
/// same-module `Type` (UDT) — the two route through entirely different
/// mechanisms (vtable dispatch vs. a flat frame offset).
pub(super) fn member_access_base_is_class(module: &BoundModule, base: NodeId) -> bool {
    match module.resolutions.get(&base.0) {
        Some(NameResolution::Local { proc_idx, local_idx }) => {
            match module.procs.get(*proc_idx).and_then(|p| p.locals.get(*local_idx)) {
                Some(v) => match &v.vba_type {
                    VbaType::UserDefined(sym) => module.class_field_info.contains_key(sym),
                    _ => false,
                },
                None => false,
            }
        }
        _ => false,
    }
}

/// Resolve `node_id` (a `SetAssign` target or a bare-identifier value) to a
/// plain object-typed local — a `Dim x As ClassName` / `Dim x As New
/// ClassName` local referenced by its bare name, as opposed to `o.Field`
/// (routed through `lower_class_field_set`/`_store` instead). Returns the
/// local's class symbol, frame offset, and whether it was declared `As New`
/// (which changes how a read of it must be lowered: the instance is created
/// on first use).
pub(super) fn plain_object_local(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
) -> Option<(u32, i16, bool)> {
    let ExprNode::NameRef { .. } = expr_arena.get(node_id) else {
        return None;
    };
    match ctx.module.resolutions.get(&node_id.0) {
        Some(NameResolution::Local { local_idx, .. }) => {
            let local = ctx.proc.locals.get(*local_idx)?;
            let VbaType::UserDefined(sym) = &local.vba_type else {
                return None;
            };
            if !ctx.module.class_field_info.contains_key(sym) {
                return None;
            }
            Some((*sym, ctx.local_slot(*local_idx).ok()?.frame_offset, local.is_new))
        }
        _ => None,
    }
}

/// Assign each staged argument of one class-method call its own
/// `(type_ctx, index-within-that-context's-bucket)`, in parameter
/// declaration order, which is the bucket-creation order (`DoIt(x As Long,
/// s As String)` creates the Long bucket before the String bucket, not the
/// right-to-left push order). `result_ctx` (a `Function` call in value
/// position) claims one more slot in its own return type's bucket,
/// positioned after that bucket's own argument slots (a `String` result and
/// two `String` arguments share one bucket; the result's frame offset is
/// smaller than either argument's (frame offsets decrement per allocation),
/// meaning it was allocated LAST, i.e. after the args). Returns the
/// per-argument assignment (`None` for an arg needing no staging), each
/// bucket's final size in creation order, and the result's own assignment.
pub(super) type BucketSlot = (usize, usize);

/// The result of [`bucket_method_call_slots`]: the per-argument assignment, each
/// bucket's final size in creation order, and the result's own assignment.
pub(super) type BucketedSlots = (Vec<Option<BucketSlot>>, Vec<(usize, usize)>, Option<BucketSlot>);

pub(super) fn bucket_method_call_slots(
    params: &[(VbaType, bool)],
    needs_staging: &[bool],
    result_ctx: Option<usize>,
) -> Result<BucketedSlots, LowerErrorKind> {
    fn claim(ctx: usize, order: &mut Vec<usize>, counts: &mut Vec<usize>) -> usize {
        let bucket = match order.iter().position(|&c| c == ctx) {
            Some(i) => i,
            None => {
                order.push(ctx);
                counts.push(0);
                order.len() - 1
            }
        };
        let idx = counts[bucket];
        counts[bucket] += 1;
        idx
    }
    let mut order: Vec<usize> = Vec::new();
    let mut counts: Vec<usize> = Vec::new();
    let mut assign = Vec::with_capacity(params.len());
    for ((ty, _), &needs) in params.iter().zip(needs_staging) {
        if !needs {
            assign.push(None);
            continue;
        }
        let ctx = crate::bridge::type_ctx(ty).ok_or(LowerErrorKind::UnsupportedType)?;
        assign.push(Some((ctx, claim(ctx, &mut order, &mut counts))));
    }
    let result = result_ctx.map(|ctx| (ctx, claim(ctx, &mut order, &mut counts)));
    Ok((assign, order.into_iter().zip(counts).collect(), result))
}

/// Whether a class-method argument at `arg_id` needs materializing into a
/// pool temp before the call, given its parameter's declared type/mode.
/// How each plain-variable or literal argument is passed, by parameter type and
/// mode:
/// - ByRef + a plain same-type local variable: its own address is pushed
///   (`04 <offset>`), no staging.
/// - ByVal + a plain same-type local variable, scalar type: its value is loaded
///   directly (a sized value load), no staging.
/// - ByVal + a literal/expression, scalar type: the value is pushed directly.
/// - ByRef + a literal/expression (not addressable): staged (`0x59`).
/// - `Object`, any mode: always staged (`fd 9c`, reference counting), even when
///   the source is a plain variable.
pub(super) fn class_method_arg_needs_staging(
    module: &BoundModule,
    arg_id: NodeId,
    param_ty: &VbaType,
    by_val: bool,
    expr_arena: &ExprArena,
) -> bool {
    // An `Array` argument is always staged, even when it's a plain
    // same-declared-type variable (the only shape arrays can appear as — VB6 has
    // no array literals), matching `Object`'s own unconditional staging: the
    // array-descriptor address goes into a temp rather than taking the
    // plain-variable ByRef fast path.
    if matches!(param_ty, VbaType::Object | VbaType::Array(_)) {
        return true;
    }
    let is_plain_same_type_var = matches!(expr_arena.get(arg_id), ExprNode::NameRef { .. })
        && matches!(module.resolutions.get(&arg_id.0), Some(NameResolution::Local { .. }))
        && module.types.get(&arg_id.0) == Some(param_ty);
    if is_plain_same_type_var {
        return false;
    }
    // A non-addressable source (literal/expression): ByRef needs a temp to
    // point to; ByVal just pushes the value, no address needed at all.
    !by_val
}

/// The set of class-method parameter types whose staging/addressing convention is
/// implemented (see above) - `Integer`/`Long`, `Object`, `String` (ByRef: plain
/// address; ByVal: plain value load `6c <offset>`, no staging), `Variant`
/// (plain-variable source only: ByRef is the plain address, ByVal is
/// `fc ed <offset>`), `Byte`/`Boolean`/`Single`/`Double`/`Currency`/`Date`
/// (plain-variable source: ByRef is `04 <offset>`; ByVal is the size-based load,
/// `Byte` -> `fc e0`, `Boolean` -> `6b`, `Single` -> `6c`, `Double`/`Currency`/
/// `Date` -> `6d`). Argument passing picks the load purely by size, unlike
/// general expression loads, which are type-based. `Array` (ByRef only) stages
/// the array variable's own address (its descriptor-pointer slot) into the same
/// slot region as `Long` with the generic `0x59` store and pushes nothing
/// further.
///
/// A non-addressable `Variant` argument is not implemented in either mode, so the
/// caller additionally requires a plain-variable source for `Variant`.
/// `UDT` is not implemented (`LowerErrorKind::UnsupportedNode`); ByVal needs a
/// per-shape size and copy convention, which `static_var_size`'s fixed sizes do
/// not give.
pub(super) fn class_method_param_is_supported(ty: &VbaType, by_val: bool) -> bool {
    if matches!(ty, VbaType::Array(_)) {
        return !by_val;
    }
    matches!(
        ty,
        VbaType::Integer
            | VbaType::Long
            | VbaType::Object
            | VbaType::String
            | VbaType::Variant
            | VbaType::Byte
            | VbaType::Boolean
            | VbaType::Single
            | VbaType::Double
            | VbaType::Currency
            | VbaType::Date
    )
}

/// If `func_id` resolves to a local array, return its LdAddr frame offset, element
/// type, and declared dimension count.
pub(super) fn array_local_info(
    ctx: &LowerCtx,
    func_id: NodeId,
) -> Option<(i16, VbaType, Option<u16>)> {
    if let Some(NameResolution::Local { local_idx, .. }) = ctx.module.resolutions.get(&func_id.0) {
        let var = &ctx.proc.locals[*local_idx];
        if let VbaType::Array(elem) = &var.vba_type {
            let offset = ctx.local_slot(*local_idx).ok()?.frame_offset;
            return Some((offset, (**elem).clone(), var.array_dims));
        }
    }
    None
}

/// The single subscript index of a 1-D array `Call`'s argument list.
pub(super) fn single_index(args_id: NodeId, expr_arena: &ExprArena) -> Option<NodeId> {
    if let ExprNode::ArgList { args } = expr_arena.get(args_id) {
        if args.len() == 1 {
            return Some(args[0]);
        }
    }
    None
}

/// Byte size of a Static local within its procedure's static block.
/// TODO(not implemented): the `_ => 4` fallback below is wrong for
/// `VbaType::UserDefined` (a UDT's size depends on its fields) and
/// `VbaType::Array` (a SAFEARRAY descriptor, not a fixed 4 bytes). Every
/// argument-passing call site that can reach an arbitrary `VbaType` rejects
/// these two before calling this function (see `lower_call`
/// and the runtime numeric intrinsic's own `UserDefined`/`Array` checks in
/// `intrinsics.rs`/`expr.rs`) — but this function itself has no `Result`
/// to signal the gap, so a `debug_assert` catches any NEW call site that
/// forgets to gate first, rather than staying silent.
pub(super) fn static_var_size(ty: &VbaType) -> u16 {
    debug_assert!(
        !matches!(ty, VbaType::UserDefined(_) | VbaType::Array(_)),
        "static_var_size called with an unsized type ({ty:?}) — the caller must gate \
         UDT/Array before reaching here, not rely on this function's fallback"
    );
    match ty {
        VbaType::Byte => 1,
        VbaType::Integer | VbaType::Boolean => 2,
        VbaType::Long | VbaType::Single | VbaType::String => 4,
        VbaType::Double | VbaType::Currency | VbaType::Date => 8,
        VbaType::Variant => 16,
        _ => 4,
    }
}

/// Store-access opcode bytes for a Static local of the given type. The numeric/
/// String classes use a 1- or 2-byte opcode through the per-procedure static block.
pub(super) fn static_store_op(ty: &VbaType, on_fpu: bool) -> Option<Vec<u8>> {
    Some(match ty {
        VbaType::Integer | VbaType::Boolean => vec![0x8e],
        VbaType::Long => vec![0x8f],
        VbaType::Single if on_fpu => vec![0x91],
        VbaType::Single => vec![0x8f],
        VbaType::Currency => vec![0x90],
        VbaType::Double | VbaType::Date if on_fpu => vec![0x92],
        VbaType::Double | VbaType::Date => vec![0x90],
        VbaType::Byte => vec![0xfd, 0x80],
        VbaType::String => vec![0xfd, 0x91],
        _ => return None,
    })
}

/// Load-access opcode bytes for a Static local of the given type.
pub(super) fn static_load_op(ty: &VbaType) -> Option<Vec<u8>> {
    Some(match ty {
        VbaType::Integer | VbaType::Boolean => vec![0x89],
        VbaType::Long | VbaType::String => vec![0x8a],
        VbaType::Currency => vec![0x8b],
        VbaType::Single => vec![0x8c],
        VbaType::Double | VbaType::Date => vec![0x8d],
        VbaType::Byte => vec![0xfd, 0x70],
        _ => return None,
    })
}

/// Emit a per-procedure static-block access: `0x5f <module_desc> 0x0004 <op>
/// <var_offset>`. The `0x0004` is the module field holding this single
/// procedure's static-block handle.
pub(super) fn emit_static_access(ctx: &LowerCtx, out: &mut Code, op: &[u8], var_off: u16) {
    out.push(0x5f);
    out.extend_from_slice(&ctx.module_desc.to_le_bytes());
    out.extend_from_slice(&0x0004u16.to_le_bytes());
    out.extend_from_slice(op);
    out.extend_from_slice(&var_off.to_le_bytes());
}

/// Total pushed byte size of a ByVal argument of `ty`: rounded up to a multiple
/// of 4 (Integer/Byte → 4), except 8- and 16-byte types keep their size.
pub(super) fn call_arg_bytes(ty: &VbaType) -> u16 {
    let s = static_var_size(ty);
    if s <= 4 { 4 } else { s }
}

/// The OLE Automation VARTYPE used to tag a value boxed into a runtime-call temp
/// (the byte before the fixed `0x40` marker). `None` for types whose boxed form is
/// not implemented.
pub(super) fn vba_type_to_vartype(ty: &VbaType) -> Option<u8> {
    Some(match ty {
        VbaType::Integer => 2,
        VbaType::Long => 3,
        VbaType::Single => 4,
        VbaType::Double => 5,
        VbaType::Currency => 6,
        VbaType::Date => 7,
        VbaType::String => 8,
        VbaType::Boolean => 11,
        VbaType::Byte => 17,
        _ => return None,
    })
}

/// Emit a size-based value load (load `size` bytes from a frame offset), the form
/// used to push a same-typed ByVal argument: 1→0xfc 0xe0, 2→0x6b, 4→0x6c, 8→0x6d,
/// 16->0xfc 0xed (Variant: `fc ed <offset:i16 LE>`, the same "opcode(s) + 2-byte
/// offset" shape as the other cases).
pub(super) fn emit_sized_value_load(size: u16, off: i16, buf: &mut Code) {
    match size {
        1 => buf.extend_from_slice(&[0xfc, 0xe0]),
        2 => buf.push(0x6b),
        8 => buf.push(0x6d),
        16 => buf.extend_from_slice(&[0xfc, 0xed]),
        _ => buf.push(0x6c),
    }
    buf.extend_from_slice(&off.to_le_bytes());
}

/// Frame offset of a local-variable argument (for a ByRef argument's LdAddr).
pub(super) fn arg_var_offset(ctx: &LowerCtx, arg_id: NodeId) -> Option<i16> {
    match ctx.module.resolutions.get(&arg_id.0) {
        Some(NameResolution::Local { local_idx, .. }) => {
            Some(ctx.local_slot(*local_idx).ok()?.frame_offset)
        }
        _ => None,
    }
}

/// Number of hidden 16-byte temps a String-returning runtime call needs: one per
/// boxed argument, two per omitted-Optional argument, plus the result temp.
pub(super) fn runtime_call_temp_count(sig: &[RuntimeArg]) -> usize {
    sig.iter()
        .map(|a| match a {
            RuntimeArg::Boxed => 1,
            RuntimeArg::MissingVariant => 2,
            RuntimeArg::ByVal(_) => 0,
        })
        .sum::<usize>()
        + 1
}

/// Emit the variant-temp free for a set of owned temps: a single temp uses the
/// short free (0x35); two or more use the combined free (0x36 <count*2> <offsets…>),
/// offsets in allocation order.
pub(super) fn emit_variant_temp_free(out: &mut Code, offsets: &[i16]) {
    if offsets.len() == 1 {
        out.push(0x35);
        out.extend_from_slice(&offsets[0].to_le_bytes());
    } else {
        out.push(0x36);
        out.extend_from_slice(&((offsets.len() * 2) as u16).to_le_bytes());
        for off in offsets {
            out.extend_from_slice(&off.to_le_bytes());
        }
    }
}

/// The temporaries of one String-returning runtime call, in the order they are
/// created: those of the arguments, then the one receiving the result. A caller
/// can take them before emitting unrelated operands.
pub(super) fn reserve_runtime_temps(ctx: &LowerCtx, sig: &[RuntimeArg]) -> Vec<i16> {
    let mut temps = Vec::with_capacity(runtime_call_temp_count(sig));
    for mode in sig {
        match mode {
            // A boxed argument refers to its variable and owns nothing.
            RuntimeArg::Boxed => temps.push(ctx.take_temp(10, false)),
            // The omitted value itself owns nothing; the copy of it that is
            // passed is released.
            RuntimeArg::MissingVariant => {
                temps.push(ctx.take_temp(10, false));
                temps.push(ctx.take_temp(10, true));
            }
            RuntimeArg::ByVal(_) => {}
        }
    }
    temps.push(ctx.take_temp(10, true));
    temps
}

/// True if `node` is a `&` concatenation at least one of whose operands is a
/// String-returning runtime intrinsic call — an owned-temp concat, which uses the
/// cleanup-aware concat opcode (0xfb 0xef) over the plain one (0x2a).
pub(super) fn is_owned_concat(module: &BoundModule, node: NodeId, expr_arena: &ExprArena) -> bool {
    if !matches!(expr_arena.get(node), ExprNode::BinOp { op: BinOpKind::Cat, .. }) {
        return false;
    }
    let mut ops = Vec::new();
    flatten_concat(node, expr_arena, &mut ops);
    ops.iter()
        .any(|&o| matches!(module.builtins.get(&o.0), Some(BuiltinCall::RuntimeString { .. })))
}

/// True if `node` is `Len(<runtime-string call>)` — a `Len` whose argument is a
/// freshly-produced runtime-string result, which uses the release-aware Len opcode
/// (0xfb 0xeb) over an owned BSTR temp.
pub(super) fn is_owned_len(module: &BoundModule, node: NodeId, expr_arena: &ExprArena) -> bool {
    if !matches!(
        module.builtins.get(&node.0),
        Some(BuiltinCall::Unary(UnaryIntrinsic::Len))
    ) {
        return false;
    }
    if let ExprNode::Call { args, .. } = expr_arena.get(node) {
        if let Some(arg) = single_index(*args, expr_arena) {
            return matches!(module.builtins.get(&arg.0), Some(BuiltinCall::RuntimeString { .. }));
        }
    }
    false
}

/// Follow `Paren` wrappers to the inner expression node.
pub(super) fn unwrap_parens(mut node: NodeId, expr_arena: &ExprArena) -> NodeId {
    while let ExprNode::Paren { inner } = expr_arena.get(node) {
        node = *inner;
    }
    node
}

/// The release-aware string-comparison opcode (`0xfb <op>`) for an owned-operand
/// comparison — one less than the plain string-compare second byte for each operator.
pub(super) fn owned_string_compare_op(op: BinOpKind) -> Option<u8> {
    Some(match op {
        BinOpKind::Eq => 0x2f,
        BinOpKind::Ne => 0x3c,
        BinOpKind::Lt => 0x63,
        BinOpKind::Gt => 0x70,
        BinOpKind::Le => 0x49,
        BinOpKind::Ge => 0x56,
        _ => return None,
    })
}

/// True if `node` is a String relational comparison at least one of whose operands
/// is a runtime-string result — an owned-operand compare, which uses the
/// compare-into-temp opcode family wrapped by the `0x5d`/`0x55` owned markers.
pub(super) fn is_owned_compare(module: &BoundModule, node: NodeId, expr_arena: &ExprArena) -> bool {
    if let ExprNode::BinOp { op, lhs, rhs } = expr_arena.get(node) {
        if owned_string_compare_op(*op).is_some()
            && matches!(module.types.get(&lhs.0), Some(VbaType::String))
            && matches!(module.types.get(&rhs.0), Some(VbaType::String))
        {
            return matches!(module.builtins.get(&lhs.0), Some(BuiltinCall::RuntimeString { .. }))
                || matches!(module.builtins.get(&rhs.0), Some(BuiltinCall::RuntimeString { .. }));
        }
    }
    false
}
