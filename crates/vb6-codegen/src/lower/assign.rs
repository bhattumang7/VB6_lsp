use crate::constants::{Code, Constant};
use super::*;
use super::decl::*;
use super::expr::*;
use super::file_io::fixed_length;
use super::intrinsics::*;
use super::stmt::*;

pub(super) fn lower_assign(
    ctx: &LowerCtx,
    target_id: NodeId,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerError> {
    // Array element store: `a(i) = v` (target is a subscript `Call`).
    if let ExprNode::Call { func, args } = expr_arena.get(target_id) {
        return lower_array_store(ctx, *func, *args, value_id, expr_arena, out);
    }
    // Member store: `t.X = v` (UDT field) or `o.F = v` (class field) — target
    // is a `MemberAccess`. Both go through the real resolver/value-emitter or
    // vtable-dispatch chain, not the scalar bypass store this function
    // otherwise builds — neither has a frame slot of its own to feed
    // `emit_var_store`.
    // `Module.name` is a variable like any other.
    let member_target = match expr_arena.get(target_id) {
        ExprNode::MemberAccess { .. } => !ctx.names_module_variable(target_id),
        _ => false,
    };
    if let (true, ExprNode::MemberAccess { base, member, bang, .. }) =
        (member_target, expr_arena.get(target_id))
    {
        let (base, member, bang) = (*base, *member, *bang);
        if member_access_base_is_class(ctx.module, base) {
            return lower_class_field_store(ctx, base, target_id, bang, value_id, expr_arena, out);
        }
        return lower_udt_field_store(ctx, base, member, bang, value_id, expr_arena, out);
    }
    // Resolve the target first so its type can be used to coerce integer literals
    // in the value expression (e.g. `r = 1` where r is Long → Long literal).
    let resolution = ctx
        .module
        .resolutions
        .get(&target_id.0)
        .ok_or(LowerError::Unresolved)?;
    refuse_fixed_string_target(ctx, target_id)?;
    let site = AssignSite { ctx, target_id, value_id, resolution, expr_arena };

    // Each special-case shape is tried in order; the first that recognizes the
    // statement lowers it completely.
    for handler in ASSIGN_HANDLERS {
        if handler(&site, out)? {
            return Ok(());
        }
    }
    lower_plain_assign(&site, out)
}

/// One scalar assignment statement: its target (already resolved) and value.
struct AssignSite<'a> {
    ctx: &'a LowerCtx<'a>,
    target_id: NodeId,
    value_id: NodeId,
    resolution: &'a NameResolution,
    expr_arena: &'a ExprArena,
}

/// A special-case lowering: `Ok(true)` when it recognized the statement and
/// emitted it, `Ok(false)` when the statement is not of its shape.
type AssignHandler = fn(&AssignSite<'_>, &mut Code) -> Result<bool, LowerError>;

/// A store into a fixed-length string copies into its buffer, which is not
/// implemented.
fn refuse_fixed_string_target(ctx: &LowerCtx, target_id: NodeId) -> Result<(), LowerError> {
    match fixed_length(ctx, target_id) {
        Some(_) => Err(LowerError::UnsupportedType),
        None => Ok(()),
    }
}

const ASSIGN_HANDLERS: [AssignHandler; 12] = [
    assign_rtc_string,
    assign_owned_concat,
    assign_owned_len,
    assign_owned_compare,
    assign_static_local,
    assign_fixed_string_source,
    assign_variant_target,
    assign_variant_source,
    assign_class_method_result,
    assign_proc_result,
    assign_array_element,
    assign_concat_chain,
];

impl AssignSite<'_> {
    /// The target's local index when it resolves to a local.
    fn local_idx(&self) -> Option<usize> {
        match self.resolution {
            NameResolution::Local { local_idx, .. } => Some(*local_idx),
            _ => None,
        }
    }

    /// The variable the assignment names: where it lives and its type.
    fn variable(&self) -> Result<(Slot, &VbaType), LowerError> {
        variable_slot(self.ctx, self.resolution)
    }
}

/// Where a plain variable lives.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Slot {
    Frame(i16),
    ByRef(i16),
    Module(u16),
    /// A variable of another standard module.
    Imported { module: usize, var: usize },
}

impl Slot {
    /// Store the value on the stack; see `Emitter::emit_var_store` for the
    /// store contexts.
    pub(super) fn emit_store(self, ctx: &LowerCtx, store_ctx: usize, out: &mut Code) {
        let arena = NodeArena::new();
        let mut em = Emitter::new(&arena);
        self.store_with(ctx, store_ctx, &mut em);
        out.append(&em.into_code());
    }

    fn store_with(self, ctx: &LowerCtx, store_ctx: usize, em: &mut Emitter) {
        match self {
            Slot::Frame(offset) => em.emit_var_store(store_ctx, offset),
            Slot::ByRef(offset) => em.emit_byref_store(store_ctx, offset),
            Slot::Module(offset) => em.emit_global_store(store_ctx, ctx.module_desc, offset),
            Slot::Imported { module, var } => {
                em.emit_import_store(store_ctx, Constant::ModuleVariable { module, var_idx: var })
            }
        }
    }

    /// Push the variable's address.
    pub(super) fn emit_address(self, ctx: &LowerCtx, out: &mut Code) {
        match self {
            Slot::Frame(offset) => {
                out.push(0x04);
                out.extend_from_slice(&offset.to_le_bytes());
            }
            // A ByRef slot already holds the address.
            Slot::ByRef(offset) => {
                out.push(0x6c);
                out.extend_from_slice(&offset.to_le_bytes());
            }
            Slot::Module(offset) => {
                out.push(0x07);
                out.extend_from_slice(&ctx.module_desc.to_le_bytes());
                out.extend_from_slice(&offset.to_le_bytes());
            }
            Slot::Imported { module, var } => {
                let arena = NodeArena::new();
                let mut em = Emitter::new(&arena);
                em.emit_import_address(Constant::ModuleVariable { module, var_idx: var });
                out.append(&em.into_code());
            }
        }
    }
}

/// The slot and type of a variable reference. `Static` locals live in the
/// static block and are not covered.
pub(super) fn variable_slot<'a>(
    ctx: &'a LowerCtx,
    resolution: &NameResolution,
) -> Result<(Slot, &'a VbaType), LowerError> {
    match resolution {
        NameResolution::Local { local_idx, .. } => {
            if ctx.proc.locals[*local_idx].is_static {
                return Err(LowerError::UnsupportedType);
            }
            let offset = ctx.local_slots[*local_idx].frame_offset;
            Ok((Slot::Frame(offset), ctx.local_type(*local_idx)))
        }
        NameResolution::Param { param_idx, .. } => {
            let slot = &ctx.param_slots[*param_idx];
            let place = if slot.byref {
                Slot::ByRef(slot.frame_offset)
            } else {
                Slot::Frame(slot.frame_offset)
            };
            Ok((place, ctx.param_type(*param_idx)))
        }
        other => match ctx.module_variable(other) {
            Some((var, Home::Own(idx))) => {
                Ok((Slot::Module(ctx.global_offset(idx)?), &var.vba_type))
            }
            Some((var, Home::Imported { module, var: var_idx })) => {
                Ok((Slot::Imported { module, var: var_idx }, &var.vba_type))
            }
            None if super::expr::is_project_level(other) => Err(LowerError::UnsupportedNode),
            None => Err(LowerError::Unresolved),
        },
    }
}

/// The store context of a plain `=` into a variable of type `ty`.
fn store_ctx_of(ty: &VbaType, value_is_fresh_string: bool) -> Result<usize, LowerError> {
    match ty {
        // A freshly produced string is moved in, not copied.
        VbaType::String if value_is_fresh_string => Ok(9),
        // Assigning to an object variable without `Set` goes through its
        // default member.
        VbaType::Object => Err(LowerError::UnsupportedType),
        _ => load_store_ctx(ty).ok_or(LowerError::UnsupportedType),
    }
}

/// Release the staged String and Object argument temps of a class-method call
/// after the target store. A call staging both kinds at once is not
/// implemented (the relative release order).
fn emit_pending_temp_releases(
    string_temps: &[i16],
    object_temps: &[i16],
    out: &mut Code,
) -> Result<(), LowerError> {
    if !string_temps.is_empty() && !object_temps.is_empty() {
        return Err(LowerError::UnsupportedNode);
    }
    emit_temp_release_list(string_temps, out);
    emit_object_temp_release_list(object_temps, out);
    Ok(())
}

/// String-returning runtime intrinsic into a String target. Each argument is
/// pushed (right-to-left) either by value (size-load, coerced) or boxed into a
/// hidden 16-byte temp tagged with its VARTYPE (`04 <var> 4d <temp> <vt> 40`).
/// A final hidden result temp is passed by address; after the runtime call (0x0a)
/// the result is loaded (0x60), moved into the target (0x31), and the result temp
/// freed (0x35). The runtime call's constant-table index and total argument-byte
/// count follow the same convention as user calls.
fn assign_rtc_string(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    if !matches!(ctx.module.builtins.get(&site.value_id.0), Some(BuiltinCall::RtcString { .. })) {
        return Ok(false);
    }
    let (target, _) = site.variable()?;
    // Emit the runtime call (result into a hidden temp), then load the result
    // (0x60), move it into the target (0x31), and free the owned variant temps.
    let (result_temp, free_offsets) =
        emit_rtc_string_call(ctx, site.value_id, site.expr_arena, out)?;
    out.push(0x04);
    out.extend_from_slice(&result_temp.to_le_bytes());
    out.push(0x60);
    target.emit_store(ctx, 9, out);
    emit_variant_temp_free(out, &free_offsets);
    Ok(true)
}

/// An owned-temp string concatenation (a `&` chain with a runtime-string operand)
/// is lowered with the cleanup-aware concat opcode family.
fn assign_owned_concat(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    if !is_owned_concat(ctx.module, site.value_id, site.expr_arena) {
        return Ok(false);
    }
    let (target, ty) = site.variable()?;
    if !matches!(ty, VbaType::String) {
        return Ok(false);
    }
    lower_owned_concat(ctx, target, site.value_id, site.expr_arena, out)?;
    Ok(true)
}

/// `Len` of a runtime-string result (the release-aware Len form) into a Long.
fn assign_owned_len(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    if !is_owned_len(ctx.module, site.value_id, site.expr_arena) {
        return Ok(false);
    }
    let (target, ty) = site.variable()?;
    if !matches!(ty, VbaType::Long) {
        return Ok(false);
    }
    lower_owned_len(ctx, target, site.value_id, site.expr_arena, out)?;
    Ok(true)
}

/// A String comparison with a runtime-string operand into an Integer/Boolean.
fn assign_owned_compare(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    let cmp_value = unwrap_parens(site.value_id, site.expr_arena);
    if !is_owned_compare(ctx.module, cmp_value, site.expr_arena) {
        return Ok(false);
    }
    let (target, ty) = site.variable()?;
    if !matches!(ty, VbaType::Integer | VbaType::Boolean) {
        return Ok(false);
    }
    lower_owned_compare(ctx, target, cmp_value, site.expr_arena, out)?;
    Ok(true)
}

/// Static local target: the value is pushed, then stored into the procedure's
/// static block (0x5f-addressed) rather than the frame.
fn assign_static_local(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    let Some(local_idx) = site.local_idx() else {
        return Ok(false);
    };
    if !ctx.proc.locals[local_idx].is_static {
        return Ok(false);
    }
    let ty = ctx.local_type(local_idx).clone();
    let store_op = static_store_op(&ty).ok_or(LowerError::UnsupportedType)?;
    let off = ctx.static_offsets[local_idx];
    let coerce_tag = vba_type_to_node_tag(&ty);
    let mut arena = NodeArena::new();
    let root = lower_expr_coerced(ctx, site.value_id, site.expr_arena, &mut arena, coerce_tag)?;
    let root = coerce_assign_value(ctx, site.value_id, root, coerce_tag, &mut arena);
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(root, 2);
    out.append(&emitter.into_code());
    emit_static_access(ctx, out, &store_op, off);
    Ok(true)
}

/// Fixed-length-string source: `s = fx` where `fx` is `As String * n` reads the
/// fixed buffer length-aware (its address, then 0x33<len>) and moves the
/// resulting BSTR temp into the target. The source isn't a plain BSTR-pointer
/// load.
fn assign_fixed_string_source(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    if !ctx.is_variable_name(site.expr_arena, site.value_id) {
        return Ok(false);
    }
    let Some(len) = fixed_length(ctx, site.value_id) else {
        return Ok(false);
    };
    let source = ctx.module.resolutions.get(&site.value_id.0).ok_or(LowerError::Unresolved)?;
    let (source, _) = variable_slot(ctx, source)?;
    let (target, ty) = site.variable()?;
    if !matches!(ty, VbaType::String) {
        return Err(LowerError::UnsupportedType);
    }
    source.emit_address(ctx, out);
    out.push(0x33);
    out.extend_from_slice(&len.to_le_bytes());
    target.emit_store(ctx, 9, out);
    Ok(true)
}

/// Variant target: the RHS is converted into a hidden 16-byte Variant temp,
/// then variant-stored into the target (0xfc 0xf6 for a local, 0xfd 0xe6 for a
/// module variable).
fn assign_variant_target(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    if !matches!(ctx.module.types.get(&site.target_id.0), Some(VbaType::Variant)) {
        return Ok(false);
    }
    let (target, _) = site.variable()?;
    let vi = ctx.variant_next.get();
    ctx.variant_next.set(vi + 1);
    let temp_off = ctx.local_slots[ctx.variant_base + vi].frame_offset;
    emit_variant_temp_init(ctx, site.value_id, temp_off, site.expr_arena, out)?;
    match target {
        Slot::Frame(offset) => {
            out.extend_from_slice(&[0xfc, 0xf6]);
            out.extend_from_slice(&offset.to_le_bytes());
        }
        Slot::Module(offset) => {
            out.extend_from_slice(&[0xfd, 0xe6]);
            out.extend_from_slice(&ctx.module_desc.to_le_bytes());
            out.extend_from_slice(&offset.to_le_bytes());
        }
        Slot::Imported { module, var } => {
            let arena = NodeArena::new();
            let mut em = Emitter::new(&arena);
            em.emit_import_variant_move(Constant::ModuleVariable { module, var_idx: var });
            out.append(&em.into_code());
        }
        Slot::ByRef(_) => return Err(LowerError::UnsupportedNode),
    }
    Ok(true)
}

/// Initialize a hidden Variant temp from the assigned value.
fn emit_variant_temp_init(
    ctx: &LowerCtx,
    value_id: NodeId,
    temp_off: i16,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerError> {
    match expr_arena.get(value_id) {
        // Integer literal: init the temp from the inline literal (0x28 index
        // 0x3c0): 0x28 <temp> <2-byte int>.
        ExprNode::Literal { lit: AstLit::Int(n) } => {
            out.push(0x28);
            out.extend_from_slice(&temp_off.to_le_bytes());
            out.extend_from_slice(&(*n as i16).to_le_bytes());
        }
        // Long variable: load it, then convert Long->Variant into the temp
        // (0xfd 0x69 = value-emitter index 0x269).
        _ if ctx.is_variable_name(expr_arena, value_id)
            && matches!(ctx.module.types.get(&value_id.0), Some(VbaType::Long)) =>
        {
            out.append(&lower_expr_to_bytes(ctx, value_id, expr_arena)?);
            out.push(0xfd);
            out.push(0x69);
            out.extend_from_slice(&temp_off.to_le_bytes());
        }
        // `Empty` / `Null` initialize the temp directly: 0xfc 0x67 / 0xfc 0x64.
        ExprNode::Literal { lit: AstLit::Empty } => {
            out.extend_from_slice(&[0xfc, 0x67]);
            out.extend_from_slice(&temp_off.to_le_bytes());
        }
        ExprNode::Literal { lit: AstLit::Null } => {
            out.extend_from_slice(&[0xfc, 0x64]);
            out.extend_from_slice(&temp_off.to_le_bytes());
        }
        _ => return Err(LowerError::UnsupportedNode),
    }
    Ok(())
}

/// Variant source into a non-Variant scalar target: a Variant is read by
/// address (0x04), converted to the target type, then stored.
fn assign_variant_source(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    let value_id = site.value_id;
    if !ctx.is_variable_name(site.expr_arena, value_id)
        || !matches!(ctx.module.types.get(&value_id.0), Some(VbaType::Variant))
    {
        return Ok(false);
    }
    let source = ctx.module.resolutions.get(&value_id.0).ok_or(LowerError::Unresolved)?;
    let (source, _) = variable_slot(ctx, source)?;
    // A ByRef Variant parameter is not read by this path.
    if matches!(source, Slot::ByRef(_)) {
        return Err(LowerError::UnsupportedNode);
    }
    let (target, ty) = site.variable()?;
    let target_tag = vba_type_to_node_tag(ty).ok_or(LowerError::UnsupportedType)?;
    let store_ctx = store_ctx_of(ty, false)?;
    source.emit_address(ctx, out);
    let arena = NodeArena::new();
    let mut em = Emitter::new(&arena);
    // Variant (tag 0xf) → target conversion, then the plain target store.
    em.emit_conversion(target_tag as i32, 0xf);
    target.store_with(ctx, store_ctx, &mut em);
    out.append(&em.into_code());
    Ok(true)
}

/// Class-member Function call as the RHS: `r = o.Method(args)` — emit the
/// vtable-dispatch call with a result temp (`lower_class_method_call`,
/// `is_value = true`), then store the loaded-back result into the target.
/// An `Object`-returning method belongs to the `Set` spelling (VB6
/// requires `Set r = o.Method(...)` for an Object result) — that shape is
/// handled by `lower_set_assign`/`lower_set_from_class_method_call`
/// instead, so it's excluded here rather than guessed.
fn assign_class_method_result(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    let expr_arena = site.expr_arena;
    let ExprNode::Call { func, args } = expr_arena.get(site.value_id) else {
        return Ok(false);
    };
    let ExprNode::MemberAccess { base, .. } = expr_arena.get(*func) else {
        return Ok(false);
    };
    let (base, func, args) = (*base, *func, *args);
    if !member_access_base_is_class(ctx.module, base) {
        return Ok(false);
    }
    // Target type drives the store — VB6 requires the
    // target's declared type to match the function's return type,
    // so a plain-`Assign` `Object`-typed target here means the
    // source wrote it (`r = o.Method()` with `r As Object`),
    // which is invalid VB6 (`Set` is required); reject rather
    // than guess. `module.types` has no entry for a `Call` node
    // (the binder never records one), so the RHS's type is read
    // off the resolved TARGET local instead.
    let (target, target_ty) = site.variable()?;
    let target_ty = target_ty.clone();
    if matches!(target_ty, VbaType::Object) {
        return Err(LowerError::UnsupportedNode);
    }
    let (pending_releases, pending_object_releases, _) =
        lower_class_method_call(ctx, base, func, args, ClassCallMode::VALUE, expr_arena, out)?;
    // A String result's temp is read back via the `0x3e`
    // steal-load (see `lower_class_method_call`) — it must be
    // consumed with the move-store (ctx 9), the same rule
    // used for a class-member Get returning
    // String (`value_is_class_get_string` below).
    let sctx = store_ctx_of(&target_ty, true)?;
    target.emit_store(ctx, sctx, out);
    // The staged String/Object argument temps' release comes after the target
    // store — see `lower_class_method_call`'s own doc comment on its returned
    // temps.
    emit_pending_temp_releases(&pending_releases, &pending_object_releases, out)?;
    Ok(true)
}

/// Function call as the RHS: `r = F(args)` — emit the result-producing call
/// (0x5e, result left on the stack), then store the result into the target.
fn assign_proc_result(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    let ExprNode::Call { func, args } = site.expr_arena.get(site.value_id) else {
        return Ok(false);
    };
    if !names_procedure(ctx.module.resolutions.get(&func.0)) {
        return Ok(false);
    }
    lower_call(ctx, *func, *args, true, site.expr_arena, out)?;
    let (target, ty) = site.variable()?;
    let sctx = store_ctx_of(ty, false)?;
    target.emit_store(ctx, sctx, out);
    Ok(true)
}

/// Array element load as the RHS: `r = a(i)` — push the Long index, LdAddr the
/// array descriptor, the element-load opcode (0x9e for Long), then store to the
/// target.
fn assign_array_element(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    let ExprNode::Call { func, args } = site.expr_arena.get(site.value_id) else {
        return Ok(false);
    };
    let Some((arr_off, elem, _dims)) = array_local_info(ctx, *func) else {
        return Ok(false);
    };
    let idx = single_index(*args, site.expr_arena).ok_or(LowerError::UnsupportedNode)?;
    let load_op: u8 = match elem {
        VbaType::Long => 0x9e,
        VbaType::Integer => 0x9d,
        _ => return Err(LowerError::UnsupportedNode),
    };
    out.append(&lower_expr_to_bytes_coerced(ctx, idx, site.expr_arena, Some(8))?);
    out.push(0x04);
    out.extend_from_slice(&arr_off.to_le_bytes());
    out.push(load_op);
    let (target, ty) = site.variable()?;
    let sctx = store_ctx_of(ty, false)?;
    target.emit_store(ctx, sctx, out);
    Ok(true)
}

/// String concatenation chain `s = a & b & c`: emit the first concat, then for
/// each further operand materialize the running result to a hidden temp
/// (store-keep 0x23) and concat. The final result is moved into the target
/// (0x31); the intermediate temps are then freed (0x2f) for BSTR cleanup.
fn assign_concat_chain(site: &AssignSite, out: &mut Code) -> Result<bool, LowerError> {
    let ctx = site.ctx;
    let is_string_cat = matches!(ctx.module.types.get(&site.target_id.0), Some(VbaType::String))
        && matches!(
            site.expr_arena.get(site.value_id),
            ExprNode::BinOp { op: BinOpKind::Cat, .. }
        );
    if !is_string_cat {
        return Ok(false);
    }
    let (target, _) = site.variable()?;
    let mut ops = Vec::new();
    flatten_concat(site.value_id, site.expr_arena, &mut ops);
    let temps = emit_concat_operands(ctx, &ops, site.expr_arena, out)?;
    target.emit_store(ctx, 9, out);
    // Release the tracked temps: a single 0x2f, or 0x32 <byte-len> <offsets…>.
    emit_temp_release_list(&temps, out);
    Ok(true)
}

/// Emit a concatenation chain's operands and `&` steps, returning the hidden
/// temps to release. Every operand that materializes a fresh BSTR (a converted
/// numeric or a fixed-length string) is store-kept (0x23) to a temp for later
/// cleanup; so is every intermediate concat result except the last.
pub(super) fn emit_concat_operands(
    ctx: &LowerCtx,
    ops: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<Vec<i16>, LowerError> {
    let mut temps: Vec<i16> = Vec::new();
    for (i, &op) in ops.iter().enumerate() {
        emit_concat_operand(ctx, op, expr_arena, out)?;
        if concat_operand_is_fresh(ctx.module, ctx.proc, op) {
            temps.push(alloc_concat_temp(ctx, out));
        }
        if i >= 1 {
            out.push(0x2a);
            if i < ops.len() - 1 {
                temps.push(alloc_concat_temp(ctx, out));
            }
        }
    }
    Ok(temps)
}

/// The generic scalar assignment: the value is lowered coerced to the target's
/// type and stored into the target's local, parameter or module-variable slot.
fn lower_plain_assign(site: &AssignSite, out: &mut Code) -> Result<(), LowerError> {
    let ctx = site.ctx;
    let (value_id, expr_arena) = (site.value_id, site.expr_arena);
    let coerce_tag = match site.resolution {
        NameResolution::Local { local_idx, .. } => vba_type_to_node_tag(ctx.local_type(*local_idx)),
        NameResolution::Param { param_idx, .. } => vba_type_to_node_tag(ctx.param_type(*param_idx)),
        other => ctx
            .module_variable(other)
            .and_then(|(var, _)| vba_type_to_node_tag(&var.vba_type)),
    };

    let mut arena = NodeArena::new();
    let value_root = lower_expr_coerced(ctx, value_id, expr_arena, &mut arena, coerce_tag)?;
    let value_root = coerce_assign_value(ctx, value_id, value_root, coerce_tag, &mut arena);
    let value_is_fresh_string = value_is_fresh_string(ctx, value_id, expr_arena, &arena, value_root);

    let mut emitter = Emitter::new(&arena);
    // A UDT field reference on the RHS (`y = t.X`) resolved through the
    // real resolver chain and left its `SymbolContext` in this side channel
    // (see `lower_udt_field_access`) — attach it before emitting.
    if let Some(sym) = ctx.member_symbol.borrow_mut().take() {
        emitter = emitter.with_symbol_context(sym);
    }
    // The assigned value is an rvalue: emit it in value context (2). This is the
    // context that selects the typed floating-point push forms (Double/Date push
    // 0xfa, Single push 0xf9); context 0 would fall to the untyped push (0xf6/0xf5).
    emitter.emit_expr(value_root, 2);
    emit_target_store(site, &mut emitter, value_is_fresh_string)?;
    out.append(&emitter.into_code());
    Ok(())
}

/// A String target receives a *move* store (0x31, ctx 9) when the value is a
/// freshly-produced temp — a `&` concatenation, a numeric→String coercion (0x78),
/// a `CStr` explicit conversion (0x7c), or a class-member Property Get/field
/// returning String (its own steal-load, `0x3e`, already zeroed the source
/// temp — see `ClassFieldRef::is_string`) — and a *copy* store (0x43, ctx 8)
/// when it is a plain string variable. The move avoids an extra BSTR
/// allocation (and, for the class-Get case, is the ONLY correct store: the
/// steal-load leaves nothing else owning the value to release later).
fn value_is_fresh_string(
    ctx: &LowerCtx,
    value_id: NodeId,
    expr_arena: &ExprArena,
    arena: &NodeArena,
    value_root: NodeRef,
) -> bool {
    let value_is_class_get_string = matches!(
        expr_arena.get(value_id),
        ExprNode::MemberAccess { base, .. } if member_access_base_is_class(ctx.module, *base)
    ) && matches!(ctx.module.types.get(&value_id.0), Some(VbaType::String));
    matches!(
        expr_arena.get(value_id),
        ExprNode::BinOp { op: BinOpKind::Cat, .. }
    ) || matches!(arena.get(value_root).opcode(), 0x78 | 0x7c)
        || value_is_class_get_string
}

/// Append the typed store of the already-emitted value into the target slot.
fn emit_target_store(
    site: &AssignSite,
    emitter: &mut Emitter,
    value_is_fresh_string: bool,
) -> Result<(), LowerError> {
    let (slot, ty) = site.variable()?;
    let sctx = store_ctx_of(ty, value_is_fresh_string)?;
    slot.store_with(site.ctx, sctx, emitter);
    Ok(())
}

/// `Set o.P = v` (an explicit `Property Set` call). Unlike plain `Assign`,
/// `Set`'s target is restricted here to a `MemberAccess` resolving to a class
/// Property Set — `Set localVar = v` (assigning a bare object variable, no
/// vtable call) is a distinct, unimplemented case gated below.
pub(super) fn lower_set_assign(
    ctx: &LowerCtx,
    target_id: NodeId,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerError> {
    if let ExprNode::MemberAccess { base, bang, .. } = expr_arena.get(target_id) {
        let (base, bang) = (*base, *bang);
        if member_access_base_is_class(ctx.module, base) {
            return lower_class_field_set(ctx, base, target_id, bang, value_id, expr_arena, out);
        }
    }
    if let Some((target_class, dest_off, _)) = plain_object_local(ctx, target_id, expr_arena) {
        return lower_set_plain_object_local(ctx, target_class, dest_off, value_id, expr_arena, out);
    }
    // `Set x = o.P` where `x` is declared a plain `Object` (not a specific
    // class type): only the class-member-Get value shape is implemented for
    // this target kind (see `lower_set_from_class_get`); every other RHS
    // shape against an `Object`-typed target is rejected there.
    if let Some(dest_off) = object_typed_local(ctx, target_id, expr_arena) {
        return lower_set_from_class_get(ctx, dest_off, value_id, expr_arena, out);
    }
    Err(LowerError::UnsupportedNode)
}

/// A plain `Object`-typed local (`Dim x As Object`) — distinct from
/// `plain_object_local`, which only matches a specific-class-typed
/// (`UserDefined`) local.
fn object_typed_local(ctx: &LowerCtx, node_id: NodeId, expr_arena: &ExprArena) -> Option<i16> {
    let ExprNode::NameRef { .. } = expr_arena.get(node_id) else {
        return None;
    };
    match ctx.module.resolutions.get(&node_id.0) {
        Some(NameResolution::Local { local_idx, .. }) => {
            let local = ctx.proc.locals.get(*local_idx)?;
            if !matches!(local.vba_type, VbaType::Object) {
                return None;
            }
            Some(ctx.local_slots[*local_idx].frame_offset)
        }
        _ => None,
    }
}

/// `Set localVar = v` where `localVar` is a plain object-typed local (no
/// vtable dispatch — `o.Field`/`o.Property` route through
/// `lower_class_field_set` instead). Three source forms are handled:
///
/// - `Set o = New ClassName`: `fd f4 <create-idx>` (construct, unreferenced;
///   ownership is established by the store) then `19 <dest>` (pop, AddRef,
///   release the old value and store).
/// - `Set o = otherObjLocal` where `otherObjLocal` was declared `As New`:
///   `04 <src>` then `56 <create-idx>` (read `*src`; if null, construct and store
///   back; the pushed result is already owned) then `fc f8 <dest>` (pop, release
///   the old value and store without AddRef).
/// - `Set o = Nothing`: `fc 63` (push 0) then `3d <type-idx>` (coerce to `o`'s
///   declared class; its constant entry is separate from the create entry but
///   shares the table) then `19 <dest>`.
///
/// A plain (non-`As New`) object local read as a `Set` source, a `New` of a
/// class other than the target's declared type, and a mismatched-class
/// variable-to-variable copy are not implemented.
pub(super) fn lower_set_plain_object_local(
    ctx: &LowerCtx,
    target_class: u32,
    dest_off: i16,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerError> {
    match expr_arena.get(value_id) {
        ExprNode::New { type_spec } => {
            let ExprNode::UserType { name, .. } = expr_arena.get(*type_spec) else {
                return Err(LowerError::UnsupportedNode);
            };
            if *name != target_class {
                return Err(LowerError::UnsupportedType);
            }
            out.push(0xfd);
            out.push(0xf4);
            out.push_constant(Constant::ClassDescriptor(target_class));
            out.push(0x19);
            out.extend_from_slice(&(dest_off as u16).to_le_bytes());
            Ok(())
        }
        ExprNode::Nothing => {
            // `fc 63` (push literal 0, no operand of its own) then `3d
            // <type-idx>` (the typed-value coercion opcode — pops the 0,
            // reads the class's type-descriptor const-table entry, pushes a
            // typed-Nothing value) then the AddRef-store.
            out.push(0xfc);
            out.push(0x63);
            out.push(0x3d);
            out.push_constant(Constant::Interface(target_class));
            out.push(0x19);
            out.extend_from_slice(&(dest_off as u16).to_le_bytes());
            Ok(())
        }
        ExprNode::NameRef { .. } => {
            let Some((src_class, src_off, src_is_new)) = plain_object_local(ctx, value_id, expr_arena)
            else {
                return Err(LowerError::UnsupportedNode);
            };
            if !src_is_new || src_class != target_class {
                return Err(LowerError::UnsupportedType);
            }
            out.push(0x04);
            out.extend_from_slice(&(src_off as u16).to_le_bytes());
            out.push(0x56);
            out.push_constant(Constant::ClassDescriptor(src_class));
            out.push(0xfc);
            out.push(0xf8);
            out.extend_from_slice(&(dest_off as u16).to_le_bytes());
            Ok(())
        }
        ExprNode::MemberAccess { .. } | ExprNode::Call { .. } => {
            lower_set_class_get_to_specific_class_target(
                ctx,
                target_class,
                dest_off,
                value_id,
                expr_arena,
                out,
            )
        }
        _ => Err(LowerError::UnsupportedNode),
    }
}

/// `o.Method(args)` on a class-typed base whose declared return type is
/// `Object`: the `(base, callee, args)` node ids of the call, else `None`.
fn class_object_method_call(
    ctx: &LowerCtx,
    value_id: NodeId,
    expr_arena: &ExprArena,
) -> Option<(NodeId, NodeId, NodeId)> {
    let ExprNode::Call { func, args } = expr_arena.get(value_id) else {
        return None;
    };
    let ExprNode::MemberAccess { base, .. } = expr_arena.get(*func) else {
        return None;
    };
    let ret_is_object = ctx
        .module
        .class_member_slots
        .get(&func.0)
        .is_some_and(|r| matches!(r.method_ret_type, Some(VbaType::Object)));
    (member_access_base_is_class(ctx.module, *base) && ret_is_object).then_some((*base, *func, *args))
}

/// `Set dest = o.P` where `dest` is a specific-class-typed local (`Dim x As
/// Class1`, not plain `Object`) and `o.P` is an Object-returning class-member
/// Get. A different byte sequence from the plain-`Object`-typed-target case
/// (`lower_set_from_class_get`: direct `0x51` read + `0x19` store, no
/// coercion) — assigning into a specific class needs an explicit type check
/// first: the Get's result is read back with
/// a PLAIN generic load (`0x6c`, not `0x51`) into a temp, then `0x3d
/// <type-idx>` coerces/verifies it against the TARGET's class, THEN the
/// AddRef-store (`0x19`) and a release (`0x1a`) — the same four-opcode tail
/// used for a ByRef argument write-back.
///
/// The `0x3d` operand names the interface of `dest`'s own class, which need
/// not be the class of the object the member was called on.
fn lower_set_class_get_to_specific_class_target(
    ctx: &LowerCtx,
    target_class: u32,
    dest_off: i16,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerError> {
    // `Set x = o.Method()` (a Call, not a bare Get) against the same
    // specific-class-typed target kind — byte-identical to the bare-Get case
    // below (same `0x6c`/`0x3d`/`0x19`/`0x1a` tail after the call), so this
    // Set-target convention depends only on the target's type, not on whether
    // the source is a Get or a method call.
    if let Some((base, func, args)) = class_object_method_call(ctx, value_id, expr_arena) {
        let (pending_releases, pending_object_releases, result_temp) =
            lower_class_method_call(ctx, base, func, args, ClassCallMode::VALUE_RAW_LOAD, expr_arena, out)?;
        let temp_off = result_temp.expect("is_value implies a result temp");
        out.push(0x3d);
        out.push_constant(Constant::Interface(target_class));
        out.push(0x19);
        out.extend_from_slice(&(dest_off as u16).to_le_bytes());
        out.push(0x1a);
        out.extend_from_slice(&temp_off.to_le_bytes());
        return emit_pending_temp_releases(&pending_releases, &pending_object_releases, out);
    }
    let ExprNode::MemberAccess { base, bang, .. } = expr_arena.get(value_id) else {
        return Err(LowerError::UnsupportedNode);
    };
    let (base, bang) = (*base, *bang);
    if bang || !member_access_base_is_class(ctx.module, base) {
        return Err(LowerError::UnsupportedNode);
    }
    let field = resolve_class_field(ctx, base, value_id)?;
    if !field.is_object {
        return Err(LowerError::UnsupportedType);
    }
    let get_slot = field.get_slot.ok_or(LowerError::UnsupportedNode)?;
    let frame_ctx = field.frame_ctx.ok_or(LowerError::UnsupportedType)?;
    let temp_off = ctx.class_member_slot(frame_ctx, 0);

    out.push(0x04);
    out.extend_from_slice(&temp_off.to_le_bytes());
    out.push(0x04);
    out.extend_from_slice(&(field.obj_offset as u16).to_le_bytes());
    out.push(0x24);
    out.push_constant(Constant::ClassDescriptor(field.class_sym));
    out.push(0x0d);
    out.extend_from_slice(&get_slot.to_le_bytes());
    out.push_constant(Constant::Interface(field.class_sym));
    out.push(0x6c);
    out.extend_from_slice(&temp_off.to_le_bytes());
    out.push(0x3d);
    out.push_constant(Constant::Interface(target_class));
    out.push(0x19);
    out.extend_from_slice(&(dest_off as u16).to_le_bytes());
    out.push(0x1a);
    out.extend_from_slice(&temp_off.to_le_bytes());
    Ok(())
}

/// `Set dest = o.P` where `o.P` is an Object-returning class-member Get: the
/// same vtable-Get + temp-read-back sequence as any other Get-typed access
/// (`lower_class_field_get`), landing here because the client spelling is
/// `Set`, not a plain `Assign` — followed by the AddRef-store `0x19`, the
/// same store used for `Set o = New`/`Set o = Nothing`
/// (`lower_set_plain_object_local`). Shared by both a class-typed and a
/// plain `Object`-typed `dest` local — the store itself doesn't distinguish
/// them.
///
/// Also handles `Set dest = o.Method(args)`, an Object-returning class
/// method call (not a bare Get): `lower_class_method_call` (`is_value =
/// true`) already reads the result temp back via the same `0x51` opcode
/// (see its own doc comment), so only the trailing AddRef-store needs
/// adding here, same as the Get case.
fn lower_set_from_class_get(
    ctx: &LowerCtx,
    dest_off: i16,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerError> {
    // `module.types` has no entry for a `Call` node (the binder never
    // records one) — the method's return type comes from the resolved
    // class-member slot instead.
    if let Some((base, func, args)) = class_object_method_call(ctx, value_id, expr_arena) {
        let (pending_releases, pending_object_releases, _) =
            lower_class_method_call(ctx, base, func, args, ClassCallMode::VALUE, expr_arena, out)?;
        out.push(0x19);
        out.extend_from_slice(&(dest_off as u16).to_le_bytes());
        return emit_pending_temp_releases(&pending_releases, &pending_object_releases, out);
    }
    let ExprNode::MemberAccess { base, bang, .. } = expr_arena.get(value_id) else {
        return Err(LowerError::UnsupportedNode);
    };
    let (base, bang) = (*base, *bang);
    if bang || !member_access_base_is_class(ctx.module, base) {
        return Err(LowerError::UnsupportedNode);
    }
    if !matches!(ctx.module.types.get(&value_id.0), Some(VbaType::Object)) {
        return Err(LowerError::UnsupportedType);
    }
    let mut arena = NodeArena::new();
    let value_root = lower_class_field_get(ctx, base, value_id, bang, &mut arena)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(value_root, 2);
    out.append(&emitter.into_code());
    out.push(0x19);
    out.extend_from_slice(&(dest_off as u16).to_le_bytes());
    Ok(())
}

/// Lower `t.X = v` (a UDT field assignment): build a real bound `0x2c`
/// assignment-statement node — LHS a `0x60` field reference (offset baked
/// into `word[7]`), RHS the coerced value — and emit it through the actual
/// resolver/value-emitter chain (`Emitter::emit_expr`'s `0x2c` case), the same
/// path a plain scalar assignment bypasses via the direct-store opcodes.
fn lower_udt_field_store(
    ctx: &LowerCtx,
    base: NodeId,
    member: u32,
    bang: bool,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerError> {
    if bang {
        return Err(LowerError::UnsupportedNode);
    }
    let field = resolve_udt_field(ctx, base, member)?;

    let mut arena = NodeArena::new();
    // LHS: the 0x60 member-reference node (offset in word[7]).
    let size_desc = arena.alloc(NodeArena::node(4, 0, field.field_size as u32, 0, 0, 0));
    let mut lhs_n = NodeArena::node(0x60, field.type_tag, 0, 0, 0, field.offset as u32);
    lhs_n.w[5] = size_desc.0;
    let lhs = arena.alloc(lhs_n);

    // RHS: the value in its own natural type, then an explicit conversion
    // node inserted when it differs from the field's type (same two-step
    // pattern as every other store path — `coerce_assign_value` handles the
    // literal-retype-in-place vs. explicit-conversion distinction; skipping
    // it here was a bug: an Integer literal into a Double field must emit
    // `eb` (Int->Double) before the store, not fold the literal in place).
    let rhs = lower_expr_coerced(ctx, value_id, expr_arena, &mut arena, Some(field.type_tag))?;
    let rhs = coerce_assign_value(ctx, value_id, rhs, Some(field.type_tag), &mut arena);

    // 0x2c assignment statement node: w4 = LHS, w5 = RHS, region 0 (not the
    // 0x20000 array/special-LHS region).
    let mut asn = NodeArena::node(0x2c, 0, 0, 0, 0, 0);
    asn.w[4] = lhs.0;
    asn.w[5] = rhs.0;
    let node = arena.alloc(asn);

    let mut emitter = Emitter::new(&arena).with_symbol_context(field.sym);
    emitter.emit_expr(node, 0);
    out.append(&emitter.into_code());
    Ok(())
}
