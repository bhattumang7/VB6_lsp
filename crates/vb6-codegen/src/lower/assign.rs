use vb6_sema::sema::operator_types;
use crate::constants::{Code, Constant};
use super::*;
use super::property::lower_property_assign;
use super::condition::{release_all, releasing};
use super::decl::*;
use super::expr::*;
use super::coerce::{conversion_tag, convert};
use super::file_io::fixed_length;
use super::element::is_array_element;
use super::variant_operators::{
    cvar_operand, is_string_comparison, lower_string_element_value, lower_string_or_variant_value, lower_variant_element_value, Releases,
    Transfer,
};
use super::intrinsics::*;
use super::stmt::*;

pub(super) fn lower_assign(
    ctx: &LowerCtx,
    target_id: NodeId,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if lower_property_assign(ctx, target_id, value_id, false, expr_arena, out)? {
        return Ok(());
    }
    // A `Variant` takes `CVar(x)` as it takes `x`.
    let value_id = match ctx.module.types.get(&target_id.0) {
        Some(VbaType::Variant) => cvar_operand(ctx, value_id, expr_arena).unwrap_or(value_id),
        _ => value_id,
    };
    // Array element store: `a(i) = v` (target is a subscript `Call`).
    if let ExprNode::Call { func, args } = expr_arena.get(target_id) {
        let (func, args) = (*func, *args);
        let store = |out: &mut Code| {
            lower_array_store(ctx, func, args, value_id, expr_arena, out)
        };
        // A numeric element takes what was computed from strings, which are
        // released after the store.
        return match ctx.module.types.get(&target_id.0) {
            Some(VbaType::String | VbaType::Variant | VbaType::Object) | None => store(out),
            _ => releasing(ctx, out, store),
        };
    }
    // `o.F = v` stores into a class member. `t.X = v` stores into the field of a
    // record, which is a variable like any other; so is `Module.name`.
    let mut field = None;
    if let ExprNode::MemberAccess { base, member, bang, .. } = expr_arena.get(target_id) {
        if !ctx.names_module_variable(target_id) {
            if member_access_base_is_class(ctx.module, *base) {
                return lower_class_field_store(
                    ctx, *base, target_id, *bang, value_id, expr_arena, out,
                );
            }
            if *bang {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            let found = resolve_udt_field(ctx, target_id, *base, *member)?;
            field = Some((found.slot, found.vba_type));
        }
    }
    // Resolve the target first so its type can be used to coerce integer literals
    // in the value expression (e.g. `r = 1` where r is Long → Long literal).
    let resolution = ctx.module.resolutions.get(&target_id.0);
    if field.is_none() {
        if resolution.is_none() {
            return Err(LowerErrorKind::Unresolved);
        }
        refuse_fixed_string_target(ctx, target_id)?;
    }
    if let Some((slot, ty @ (VbaType::String | VbaType::Variant))) = &field {
        return lower_record_text_store(ctx, *slot, ty, value_id, expr_arena, out);
    }
    let site = AssignSite { ctx, target_id, value_id, resolution, field, expr_arena };

    if converts_class_string(&site) {
        ctx.released_strings.replace(Some(Vec::new()));
        let lowered = run_assign_handlers(&site, out);
        let temps = ctx.released_strings.take().unwrap_or_default();
        lowered?;
        emit_temp_release_list(&temps, out);
        return Ok(());
    }
    // A number takes what was computed from strings, which are released after
    // the store.
    let number = !matches!(
        ctx.module.types.get(&target_id.0),
        Some(VbaType::String | VbaType::Variant | VbaType::Object) | None
    );
    if number {
        return releasing(ctx, out, |out| run_assign_handlers(&site, out));
    }
    // What a comparison of strings kept is released after the store.
    if ctx.module.types.get(&target_id.0) == Some(&VbaType::Variant)
        && is_string_comparison(ctx, value_id, expr_arena)
    {
        return releasing(ctx, out, |out| run_assign_handlers(&site, out));
    }
    // A call may keep strings for its arguments, released after the store.
    if string_call(ctx, value_id, expr_arena).is_some() {
        return releasing(ctx, out, |out| run_assign_handlers(&site, out));
    }
    run_assign_handlers(&site, out)
}

/// Each special-case shape is tried in order; the first that recognizes the
/// statement lowers it completely.
fn run_assign_handlers(site: &AssignSite, out: &mut Code) -> Result<(), LowerErrorKind> {
    for handler in ASSIGN_HANDLERS {
        if handler(site, out)? {
            return Ok(());
        }
    }
    lower_plain_assign(site, out)
}

/// Whether the statement converts a class's `String` field or property to the
/// number its target variable holds.
fn converts_class_string(site: &AssignSite) -> bool {
    let (ctx, expr_arena) = (site.ctx, site.expr_arena);
    let is_number = |ty: &VbaType| {
        matches!(
            ty,
            VbaType::Byte
                | VbaType::Boolean
                | VbaType::Integer
                | VbaType::Long
                | VbaType::Single
                | VbaType::Double
                | VbaType::Currency
                | VbaType::Date
        )
    };
    let Ok((_, target)) = site.variable() else {
        return false;
    };
    let mut value = unparenthesized(site.value_id, expr_arena);
    if let (Some(BuiltinCall::Convert(to)), ExprNode::Call { args, .. }) =
        (ctx.module.builtins.get(&value.0), expr_arena.get(value))
    {
        let Some(arg) = single_index(*args, expr_arena) else {
            return false;
        };
        if !is_number(to) {
            return false;
        }
        value = unparenthesized(arg, expr_arena);
    }
    is_number(target) && class_string_read(ctx, value, expr_arena).is_some()
}

/// The object and member node of `id`, when it reads a `String` field or
/// property of a class instance.
pub(super) fn class_string_read(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Option<(NodeId, NodeId)> {
    let id = unparenthesized(id, expr_arena);
    let ExprNode::MemberAccess { base, bang: false, .. } = expr_arena.get(id) else {
        return None;
    };
    let readable = member_access_base_is_class(ctx.module, *base)
        && ctx.module.types.get(&id.0) == Some(&VbaType::String)
        && ctx.module.class_member_slots.get(&id.0).is_some_and(|m| m.get_slot.is_some());
    readable.then_some((*base, id))
}

/// Read a class's `String` field or property into a temporary and push it,
/// returning the temporary for the statement to release.
pub(super) fn emit_class_string_read(
    ctx: &LowerCtx,
    (base, access): (NodeId, NodeId),
    out: &mut Code,
) -> Result<i16, LowerErrorKind> {
    let outer = ctx.released_strings.replace(Some(Vec::new()));
    let mut arena = NodeArena::new();
    let value = lower_class_field_get(ctx, base, access, false, &mut arena);
    let temps = ctx.released_strings.replace(outer).unwrap_or_default();
    let value = value?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(value, 2);
    out.append(&emitter.into_code());
    temps.first().copied().ok_or(LowerErrorKind::UnsupportedNode)
}

/// `t.X = v` for a `String` or `Variant` field. Unlike a plain variable, a field
/// does not take over a computed string: the string is kept in a temporary,
/// copied into the field, and released. A computed `Variant` is moved in and
/// its temporary released, as for an array element.
fn lower_record_text_store(
    ctx: &LowerCtx,
    target: Slot,
    ty: &VbaType,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if *ty == VbaType::String {
        // Another record's field is copied as a variable is.
        let releases = if is_record_field(ctx, value_id, expr_arena) {
            out.append(&lower_expr_to_bytes(ctx, value_id, expr_arena)?);
            Releases::default()
        } else {
            lower_string_element_value(ctx, value_id, expr_arena, out)?
        };
        let arena = NodeArena::new();
        let mut emitter = Emitter::new(&arena);
        let copy = store_ctx_of(ty, false)?;
        target.store_with(ctx, copy, false, &mut emitter);
        out.append(&emitter.into_code());
        releases.emit(out);
        return Ok(());
    }
    let mut arena = NodeArena::new();
    let value = lower_string_or_variant_value(ctx, value_id, expr_arena, &mut arena)?
        .ok_or(LowerErrorKind::UnsupportedNode)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(value.node, 2);
    out.append(&emitter.into_code());
    match value.transfer {
        Transfer::Copy => {
            emit_variant_copy(ctx, target, out);
            emit_temp_release_list(&value.strings, out);
        }
        Transfer::Move(releases) => {
            emit_variant_move(ctx, target, out);
            emit_temp_release_list(&value.strings, out);
            if !releases.is_empty() {
                emit_variant_temp_free(out, &releases);
            }
        }
    }
    Ok(())
}

/// Whether `id` reads a `String` field of a record.
fn is_record_field(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let id = unparenthesized(id, expr_arena);
    matches!(expr_arena.get(id), ExprNode::MemberAccess { base, bang: false, .. }
        if !ctx.names_module_variable(id) && !member_access_base_is_class(ctx.module, *base))
        && ctx.module.types.get(&id.0) == Some(&VbaType::String)
}

/// One scalar assignment statement: its target (already resolved) and value.
pub(super) struct AssignSite<'a> {
    pub(super) ctx: &'a LowerCtx<'a>,
    target_id: NodeId,
    pub(super) value_id: NodeId,
    resolution: Option<&'a NameResolution>,
    /// Where a record field target lives, and its type.
    field: Option<(Slot, VbaType)>,
    pub(super) expr_arena: &'a ExprArena,
}

/// A special-case lowering: `Ok(true)` when it recognized the statement and
/// emitted it, `Ok(false)` when the statement is not of its shape.
type AssignHandler = fn(&AssignSite<'_>, &mut Code) -> Result<bool, LowerErrorKind>;

/// A store into a fixed-length string copies into its buffer, which is not
/// implemented.
fn refuse_fixed_string_target(ctx: &LowerCtx, target_id: NodeId) -> Result<(), LowerErrorKind> {
    match fixed_length(ctx, target_id) {
        Some(_) => Err(LowerErrorKind::UnsupportedType),
        None => Ok(()),
    }
}

const ASSIGN_HANDLERS: [AssignHandler; 10] = [
    assign_dollar_call,
    super::variant_operators::assign_variant_operator,
    assign_owned_len,
    assign_static_local,
    assign_fixed_string_source,
    assign_variant_target,
    assign_variant_source,
    assign_class_method_result,
    assign_proc_result,
    assign_concat_chain,
];

impl AssignSite<'_> {
    /// The target's local index when it resolves to a local.
    fn local_idx(&self) -> Option<usize> {
        match self.resolution {
            Some(NameResolution::Local { local_idx, .. }) if self.field.is_none() => {
                Some(*local_idx)
            }
            _ => None,
        }
    }

    /// Whether local `idx` is a `Static` `String` variable.
    fn is_static_string(&self, idx: usize) -> bool {
        let local = &self.ctx.proc.locals[idx];
        local.is_static
            && !local.is_const
            && local.array_dims.is_none()
            && *self.ctx.local_type(idx) == VbaType::String
    }

    /// The variable the assignment names: where it lives and its type.
    pub(super) fn variable(&self) -> Result<(Slot, &VbaType), LowerErrorKind> {
        match &self.field {
            Some((slot, ty)) => Ok((*slot, ty)),
            None => {
                // A `Static` `String` takes every form of value a local does.
                if let Some(idx) = self.local_idx().filter(|&idx| self.is_static_string(idx)) {
                    let slot = Slot::Static(self.ctx.static_offsets[idx]);
                    return Ok((slot, self.ctx.local_type(idx)));
                }
                variable_slot(self.ctx, self.resolution.ok_or(LowerErrorKind::Unresolved)?)
            }
        }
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
    /// A field of a record whose address the frame slot `record` holds.
    Member { record: i16, offset: u16 },
    /// A field of a record that is a variable of another standard module.
    ImportedMember { module: usize, var: usize, offset: u16 },
    /// An offset in the procedure's static block. Only assignment targets name
    /// one.
    Static(u16),
}

impl Slot {
    /// Push the value held by a variable of context `type_ctx`.
    pub(super) fn emit_value(self, ctx: &LowerCtx, type_ctx: usize, out: &mut Code) {
        let arena = NodeArena::new();
        let mut em = Emitter::new(&arena);
        match self {
            Slot::Frame(offset) => em.emit_typed_load(type_ctx, offset),
            Slot::ByRef(offset) => em.emit_byref_load(type_ctx, offset),
            Slot::Module(offset) => em.emit_global_load(type_ctx, ctx.module_desc, offset),
            Slot::Imported { module, var } => {
                em.emit_import_load(type_ctx, Constant::ModuleVariable { module, var_idx: var })
            }
            Slot::Member { record, offset } => {
                em.emit_global_load(type_ctx, record as u16, offset)
            }
            Slot::ImportedMember { .. } => em.emit_value_of(self.storage(ctx), type_ctx),
            Slot::Static(_) => {
                em.emit_static_base(ctx.module_desc);
                em.emit_value_of(self.storage(ctx), type_ctx);
            }
        }
        out.append(&em.into_code());
    }

    /// Store the value on the stack; see `Emitter::emit_var_store` for the
    /// store contexts.
    pub(super) fn emit_store(self, ctx: &LowerCtx, store_ctx: usize, out: &mut Code) {
        let arena = NodeArena::new();
        let mut em = Emitter::new(&arena);
        self.store_with(ctx, store_ctx, true, &mut em);
        out.append(&em.into_code());
    }

    /// Store as `emit_store` does; `on_fpu` tells whether a floating-point
    /// value was left on the floating-point stack.
    pub(super) fn store_with(self, ctx: &LowerCtx, store_ctx: usize, on_fpu: bool, em: &mut Emitter) {
        // The value is on the stack; the static block goes over it.
        if matches!(self, Slot::Static(_)) {
            em.emit_static_base(ctx.module_desc);
        }
        em.emit_store_value(self.storage(ctx), store_ctx, on_fpu);
    }

    fn storage(self, ctx: &LowerCtx) -> Storage {
        match self {
            Slot::Frame(offset) => Storage::Frame(offset),
            Slot::ByRef(offset) => Storage::ByRef(offset),
            Slot::Module(offset) => Storage::Module { module_desc: ctx.module_desc, offset },
            Slot::Imported { module, var } => {
                Storage::Imported(Constant::ModuleVariable { module, var_idx: var })
            }
            // Addressed as a module's variable is, from the pointer in the slot.
            Slot::Member { record, offset } => {
                Storage::Module { module_desc: record as u16, offset }
            }
            Slot::ImportedMember { module, var, offset } => Storage::ImportedField {
                record: Constant::ModuleVariable { module, var_idx: var },
                offset,
            },
            Slot::Static(offset) => Storage::Static(offset),
        }
    }

    /// Push the `Variant` the variable holds, as a `ByVal` argument.
    pub(super) fn emit_variant_argument(self, ctx: &LowerCtx, out: &mut Code) {
        let arena = NodeArena::new();
        let mut em = Emitter::new(&arena);
        em.emit_variant_argument(self.storage(ctx));
        out.append(&em.into_code());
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
            Slot::Member { record, offset } => {
                out.push(0x07);
                out.extend_from_slice(&record.to_le_bytes());
                out.extend_from_slice(&offset.to_le_bytes());
            }
            Slot::ImportedMember { .. } => {
                let arena = NodeArena::new();
                let mut em = Emitter::new(&arena);
                em.emit_address_of(self.storage(ctx));
                out.append(&em.into_code());
            }
            Slot::Static(offset) => emit_static_access(ctx, out, &[0x06], offset),
        }
    }
}

/// The slot and type of a variable reference. `Static` locals live in the
/// static block and are not covered.
pub(super) fn variable_slot<'a>(
    ctx: &'a LowerCtx,
    resolution: &NameResolution,
) -> Result<(Slot, &'a VbaType), LowerErrorKind> {
    if ctx.is_constant(resolution) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    match resolution {
        NameResolution::Local { local_idx, .. } => {
            if ctx.proc.locals[*local_idx].is_static {
                return Err(LowerErrorKind::UnsupportedType);
            }
            let slot = ctx.local_slot(*local_idx)?;
            // A record's place is kept apart from the other locals'.
            let offset = ctx.local_udt(*local_idx).map_or(slot.frame_offset, |r| r.base_offset);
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
            None if super::expr::is_project_level(other) => Err(LowerErrorKind::UnsupportedNode),
            None => Err(LowerErrorKind::Unresolved),
        },
    }
}

/// The store context of a plain `=` into a variable of type `ty`.
fn store_ctx_of(ty: &VbaType, value_is_fresh_string: bool) -> Result<usize, LowerErrorKind> {
    match ty {
        // A freshly produced string is moved in, not copied.
        VbaType::String if value_is_fresh_string => Ok(9),
        // Assigning to an object variable without `Set` goes through its
        // default member.
        VbaType::Object => Err(LowerErrorKind::UnsupportedType),
        _ => load_store_ctx(ty).ok_or(LowerErrorKind::UnsupportedType),
    }
}

/// Release the staged String and Object argument temps of a class-method call
/// after the target store. A call staging both kinds at once is not
/// implemented (the relative release order).
fn emit_pending_temp_releases(
    string_temps: &[i16],
    object_temps: &[i16],
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if !string_temps.is_empty() && !object_temps.is_empty() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    emit_temp_release_list(string_temps, out);
    emit_object_temp_release_list(object_temps, out);
    Ok(())
}

/// `x = <$ runtime function>` with a `String` `x`: the returned string is moved
/// into the target.
fn assign_dollar_call(site: &AssignSite, out: &mut Code) -> Result<bool, LowerErrorKind> {
    let ctx = site.ctx;
    if !is_dollar_call(ctx, site.value_id) {
        return Ok(false);
    }
    let (target, ty) = site.variable()?;
    if !matches!(ty, VbaType::String) {
        return Ok(false);
    }
    let free = emit_runtime_dollar_call(ctx, site.value_id, site.expr_arena, out)?;
    target.emit_store(ctx, 9, out);
    if ctx.listed_releases() > 0 {
        // Strings are released ahead of `Variant`s.
        release_all(ctx, Releases { variants: free, ..Releases::default() });
    } else if !free.is_empty() {
        emit_variant_temp_free(out, &free);
    }
    Ok(true)
}

/// `Len` of a runtime-string result (the release-aware Len form) into a Long.
fn assign_owned_len(site: &AssignSite, out: &mut Code) -> Result<bool, LowerErrorKind> {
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

/// Static local target: the value is pushed, then stored into the procedure's
/// static block (0x5f-addressed) rather than the frame.
fn assign_static_local(site: &AssignSite, out: &mut Code) -> Result<bool, LowerErrorKind> {
    let ctx = site.ctx;
    let Some(local_idx) = site.local_idx() else {
        return Ok(false);
    };
    if !ctx.proc.locals[local_idx].is_static {
        return Ok(false);
    }
    let ty = ctx.local_type(local_idx).clone();
    // A `String` is assigned as to any variable.
    if site.is_static_string(local_idx) {
        return Ok(false);
    }
    let off = ctx.static_offsets[local_idx];
    let coerce_tag = conversion_tag(&ty).ok_or(LowerErrorKind::UnsupportedType)?;
    let mut arena = NodeArena::new();
    let root = lower_expr(ctx, site.value_id, site.expr_arena, &mut arena)?;
    let root = coerce_assign_value(ctx, site.value_id, root, coerce_tag, &mut arena)?;
    let mut emitter = Emitter::new(&arena);
    let on_fpu = emitter.emit_expr(root, 2) & 1 != 0;
    out.append(&emitter.into_code());
    let store_op = static_store_op(&ty, on_fpu).ok_or(LowerErrorKind::UnsupportedType)?;
    emit_static_access(ctx, out, &store_op, off);
    Ok(true)
}

/// Fixed-length-string source: `s = fx` where `fx` is `As String * n` reads the
/// fixed buffer length-aware (its address, then 0x33<len>) and moves the
/// resulting BSTR temp into the target. The source isn't a plain BSTR-pointer
/// load.
fn assign_fixed_string_source(site: &AssignSite, out: &mut Code) -> Result<bool, LowerErrorKind> {
    let ctx = site.ctx;
    if !ctx.is_variable_name(site.expr_arena, site.value_id) {
        return Ok(false);
    }
    let Some(len) = fixed_length(ctx, site.value_id) else {
        return Ok(false);
    };
    let source = ctx.module.resolutions.get(&site.value_id.0).ok_or(LowerErrorKind::Unresolved)?;
    let (source, _) = variable_slot(ctx, source)?;
    let (target, ty) = site.variable()?;
    if !matches!(ty, VbaType::String) {
        return Err(LowerErrorKind::UnsupportedType);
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
fn assign_variant_target(site: &AssignSite, out: &mut Code) -> Result<bool, LowerErrorKind> {
    let ctx = site.ctx;
    if !matches!(ctx.module.types.get(&site.target_id.0), Some(VbaType::Variant)) {
        return Ok(false);
    }
    let (target, _) = site.variable()?;
    if super::variant_operators::assign_number_to_variant(site, target, out)? {
        return Ok(true);
    }
    // A `String` or `Variant` that is not computed is copied; a computed
    // string is moved in with the `Variant` made of it.
    let mut arena = NodeArena::new();
    if let Some(value) =
        lower_string_or_variant_value(ctx, site.value_id, site.expr_arena, &mut arena)?
    {
        let mut emitter = Emitter::new(&arena);
        emitter.emit_expr(value.node, 2);
        out.append(&emitter.into_code());
        match value.transfer {
            Transfer::Copy => emit_variant_copy(ctx, target, out),
            Transfer::Move(_) => emit_variant_move(ctx, target, out),
        }
        emit_temp_release_list(&value.strings, out);
        return Ok(true);
    }
    let temp_off = ctx.take_temp(10, false);
    emit_variant_temp_init(ctx, site.value_id, temp_off, site.expr_arena, out)?;
    emit_variant_move(ctx, target, out);
    Ok(true)
}

/// Move the `Variant` temporary whose address is on the stack into `target`.
pub(super) fn emit_variant_move(ctx: &LowerCtx, target: Slot, out: &mut Code) {
    let arena = NodeArena::new();
    let mut em = Emitter::new(&arena);
    em.emit_variant_move(target.storage(ctx));
    out.append(&em.into_code());
}

/// Copy the `Variant` whose address is on the stack into `target`.
pub(super) fn emit_variant_copy(ctx: &LowerCtx, target: Slot, out: &mut Code) {
    let arena = NodeArena::new();
    let mut em = Emitter::new(&arena);
    em.emit_variant_copy(target.storage(ctx));
    out.append(&em.into_code());
}

/// Initialize a hidden Variant temp from the assigned value.
pub(super) fn emit_variant_temp_init(
    ctx: &LowerCtx,
    value_id: NodeId,
    temp_off: i16,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    match expr_arena.get(value_id) {
        // Integer literal: init the temp from the inline literal (0x28 index
        // 0x3c0): 0x28 <temp> <2-byte int>.
        ExprNode::Literal { lit: AstLit::Int(n) } => {
            out.push(0x28);
            out.extend_from_slice(&temp_off.to_le_bytes());
            out.extend_from_slice(&(*n as i16).to_le_bytes());
        }
        // A negated integer literal is one constant.
        ExprNode::UnOp { op: UnOpKind::Neg, operand }
            if matches!(expr_arena.get(*operand), ExprNode::Literal { lit: AstLit::Int(n) } if *n != i32::from(i16::MIN)) =>
        {
            let ExprNode::Literal { lit: AstLit::Int(n) } = expr_arena.get(*operand) else {
                return Err(LowerErrorKind::UnsupportedNode);
            };
            out.push(0x28);
            out.extend_from_slice(&temp_off.to_le_bytes());
            out.extend_from_slice(&(-*n as i16).to_le_bytes());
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
        _ => return Err(LowerErrorKind::UnsupportedNode),
    }
    Ok(())
}

/// Variant source into a non-Variant scalar target: a Variant is read by
/// address (0x04), converted to the target type, then stored.
fn assign_variant_source(site: &AssignSite, out: &mut Code) -> Result<bool, LowerErrorKind> {
    let ctx = site.ctx;
    let value_id = site.value_id;
    if assign_variant_element_source(site, out)? {
        return Ok(true);
    }
    if !ctx.is_variable_name(site.expr_arena, value_id)
        || !matches!(ctx.module.types.get(&value_id.0), Some(VbaType::Variant))
    {
        return Ok(false);
    }
    let source = ctx.module.resolutions.get(&value_id.0).ok_or(LowerErrorKind::Unresolved)?;
    let (source, _) = variable_slot(ctx, source)?;
    let (target, ty) = site.variable()?;
    let target_tag = conversion_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?;
    // The string made of a `Variant` is a new one, so it is moved in.
    let store_ctx = store_ctx_of(ty, true)?;
    source.emit_address(ctx, out);
    let arena = NodeArena::new();
    let mut em = Emitter::new(&arena);
    // Variant (tag 0xf) → target conversion, then the plain target store.
    em.emit_conversion(target_tag as i32, 0xf);
    target.store_with(ctx, store_ctx, true, &mut em);
    out.append(&em.into_code());
    Ok(true)
}

/// `x = v(i)` with a `Variant` element: the element is converted into the
/// target's type and stored.
fn assign_variant_element_source(
    site: &AssignSite,
    out: &mut Code,
) -> Result<bool, LowerErrorKind> {
    let ctx = site.ctx;
    let value_id = unparenthesized(site.value_id, site.expr_arena);
    if !matches!(ctx.module.types.get(&value_id.0), Some(VbaType::Variant))
        || !is_array_element(ctx, value_id, site.expr_arena)
    {
        return Ok(false);
    }
    let (target, ty) = site.variable()?;
    if matches!(ty, VbaType::Variant) {
        return Ok(false);
    }
    let target_tag = conversion_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?;
    let store_ctx = store_ctx_of(ty, true)?;
    let mut arena = NodeArena::new();
    let element = lower_variant_element_value(ctx, value_id, site.expr_arena, &mut arena)?;
    let mut em = Emitter::new(&arena);
    em.emit_expr(element, 2);
    em.emit_conversion(i32::from(target_tag), 0xf);
    target.store_with(ctx, store_ctx, true, &mut em);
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
fn assign_class_method_result(site: &AssignSite, out: &mut Code) -> Result<bool, LowerErrorKind> {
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
    // A plain assignment to an `Object` needs `Set`.
    let (target, target_ty) = site.variable()?;
    let target_ty = target_ty.clone();
    if matches!(target_ty, VbaType::Object) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let ret_ty = class_method_ret_type(ctx, base, func).ok_or(LowerErrorKind::Unresolved)?;
    let mut call = Code::new();
    let (pending_releases, pending_object_releases, _) =
        lower_class_method_call(ctx, base, func, args, ClassCallMode::VALUE, expr_arena, &mut call)?;
    // A String result's temp is read back via the `0x3e`
    // steal-load (see `lower_class_method_call`) — it must be
    // consumed with the move-store (ctx 9), the same rule
    // used for a class-member Get returning
    // String (`value_is_class_get_string` below).
    let sctx = store_ctx_of(&target_ty, true)?;
    if ret_ty == target_ty {
        out.append(&call);
        target.emit_store(ctx, sctx, out);
    } else {
        // A converted `String` would have to be released, which is not
        // implemented.
        let source = conversion_tag(&ret_ty).filter(|_| ret_ty != VbaType::String);
        let (Some(source), Some(tag)) = (source, conversion_tag(&target_ty)) else {
            return Err(LowerErrorKind::UnsupportedType);
        };
        let mut arena = NodeArena::new();
        let offset = arena.alloc_code(&call);
        let value = arena.alloc(NodeArena::node(0x7e, source, offset, call.len() as u32, 0, 0));
        let value = convert(source, value, tag, &mut arena)?;
        let mut emitter = Emitter::new(&arena);
        let on_fpu = emitter.emit_expr(value, 2) != 0;
        target.store_with(ctx, sctx, on_fpu, &mut emitter);
        out.append(&emitter.into_code());
    }
    // The staged String/Object argument temps' release comes after the target
    // store — see `lower_class_method_call`'s own doc comment on its returned
    // temps.
    emit_pending_temp_releases(&pending_releases, &pending_object_releases, out)?;
    Ok(true)
}

/// Function call as the RHS: `r = F(args)` with `r` of the result's type:
/// emit the call, then store the result into the target. A string result is
/// moved in, not copied. A result needing conversion takes the general path.
fn assign_proc_result(site: &AssignSite, out: &mut Code) -> Result<bool, LowerErrorKind> {
    let ctx = site.ctx;
    // A name without parentheses is a call with no arguments.
    let (func, args) = match site.expr_arena.get(site.value_id) {
        ExprNode::Call { func, args } => (func, args),
        ExprNode::NameRef { .. } | ExprNode::MemberAccess { .. } => {
            (&site.value_id, &site.value_id)
        }
        _ => return Ok(false),
    };
    let Some((proc, _)) =
        ctx.module.resolutions.get(&func.0).and_then(|resolution| ctx.procedure(resolution))
    else {
        return Ok(false);
    };
    let (target, ty) = site.variable()?;
    if *ty != proc.ret_type {
        return Ok(false);
    }
    let sctx = store_ctx_of(ty, true)?;
    if !lower_own_function_value(ctx, *func, *args, site.expr_arena, out)? {
        lower_call(ctx, *func, *args, true, site.expr_arena, out)?;
    }
    target.emit_store(ctx, sctx, out);
    Ok(true)
}

/// `s = a & b`: the join is made, moved into the target, and the temporaries
/// kept for it are released.
fn assign_concat_chain(site: &AssignSite, out: &mut Code) -> Result<bool, LowerErrorKind> {
    let ctx = site.ctx;
    let is_string_join = matches!(ctx.module.types.get(&site.target_id.0), Some(VbaType::String))
        && join_parts(ctx, site.value_id, site.expr_arena).is_some();
    if !is_string_join {
        return Ok(false);
    }
    let (target, _) = site.variable()?;
    let temps = emit_concat_operands(ctx, site.value_id, site.expr_arena, out)?;
    target.emit_store(ctx, 9, out);
    // Release the tracked temps: a single 0x2f, or 0x32 <byte-len> <offsets…>.
    emit_temp_release_list(&temps, out);
    Ok(true)
}

/// The callee and argument list of a call of a procedure that returns a
/// `String`. A name without parentheses is a call with no arguments.
pub(super) fn string_call(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Option<(NodeId, NodeId)> {
    let (func, args) = match expr_arena.get(id) {
        ExprNode::Call { func, args } => (*func, *args),
        ExprNode::NameRef { .. } | ExprNode::MemberAccess { .. } => (id, id),
        _ => return None,
    };
    if is_dollar_call(ctx, id) {
        return Some((func, args));
    }
    let resolution = ctx.module.resolutions.get(&func.0)?;
    let (proc, _) = ctx.procedure(resolution)?;
    (proc.ret_type == VbaType::String).then_some((func, args))
}

/// Whether `id` calls a runtime function written with `$`.
fn is_dollar_call(ctx: &LowerCtx, id: NodeId) -> bool {
    matches!(ctx.module.builtins.get(&id.0), Some(BuiltinCall::RuntimeString { .. }))
}

/// Push the `String` a procedure or a `$` runtime function returns. `id` is the
/// call, as given to [`string_call`].
pub(super) fn emit_string_call(
    ctx: &LowerCtx,
    id: NodeId,
    (func, args): (NodeId, NodeId),
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if is_dollar_call(ctx, id) {
        // A `Variant` temporary released along with the statement's strings is
        // only implemented where the result is assigned to a variable.
        if !emit_runtime_dollar_call(ctx, id, expr_arena, out)?.is_empty() {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        return Ok(());
    }
    lower_call(ctx, func, args, true, expr_arena, out)?;
    Ok(())
}

/// The two sides of `id` when it joins strings: `&`, or `+` of two strings.
/// Parentheses around the whole do not matter.
pub(super) fn join_parts(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<(NodeId, NodeId)> {
    let id = unparenthesized(id, expr_arena);
    match expr_arena.get(id) {
        ExprNode::BinOp { op: BinOpKind::Cat, lhs, rhs } => Some((*lhs, *rhs)),
        ExprNode::BinOp { op: BinOpKind::Add, lhs, rhs }
            if ctx.module.types.get(&id.0) == Some(&VbaType::String) =>
        {
            Some((*lhs, *rhs))
        }
        _ => None,
    }
}

/// The operands joined by `id` and by the joins inside it, in source order.
pub(super) fn join_leaves(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Vec<NodeId> {
    match join_parts(ctx, id, expr_arena) {
        Some((lhs, rhs)) => {
            let mut leaves = join_leaves(ctx, lhs, expr_arena);
            leaves.extend(join_leaves(ctx, rhs, expr_arena));
            leaves
        }
        None => vec![unparenthesized(id, expr_arena)],
    }
}

/// How one side of a join gets hold of the string it has made.
enum Held {
    /// A variable or constant: nothing to release.
    Borrowed,
    /// A new string, still to be kept in a temporary.
    New,
    /// Already kept in this temporary.
    Kept(i16),
}

/// Push the join `id`, leaving the joined string on the stack. Returns the
/// temporaries kept for the operands, in release order.
///
/// Constants are joined when the statement runs, like any other operands.
pub(super) fn emit_concat_operands(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<Vec<i16>, LowerErrorKind> {
    let (lhs, rhs) = join_parts(ctx, id, expr_arena).ok_or(LowerErrorKind::UnsupportedNode)?;
    let mut temps = Vec::new();
    emit_join(ctx, [lhs, rhs], expr_arena, out, &mut temps)?;
    Ok(temps)
}

/// Both sides are evaluated before either is kept, so the temporaries of their
/// own parts are taken first. Returns the type of the join.
fn emit_join(
    ctx: &LowerCtx,
    sides: [NodeId; 2],
    expr_arena: &ExprArena,
    out: &mut Code,
    temps: &mut Vec<i16>,
) -> Result<VbaType, LowerErrorKind> {
    let mut evaluated = Vec::with_capacity(2);
    for side in sides {
        let mut code = Code::new();
        let (ty, held) = emit_join_side(ctx, side, expr_arena, &mut code, temps)?;
        evaluated.push((ty, held, code));
    }
    // A join that makes a `Variant` (a `Boolean` or a date with a `String`,
    // among others) is made in temporaries of its own.
    let types = operator_types(BinOpKind::Cat, &evaluated[0].0, &evaluated[1].0)
        .filter(|types| types.result == VbaType::String)
        .ok_or(LowerErrorKind::UnsupportedType)?;
    for (_, held, code) in evaluated {
        out.append(&code);
        match held {
            Held::Borrowed => {}
            Held::New => temps.push(alloc_concat_temp(ctx, out)),
            Held::Kept(temp) => temps.push(temp),
        }
    }
    out.push(0x2a);
    Ok(types.result)
}

fn emit_join_side(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
    temps: &mut Vec<i16>,
) -> Result<(VbaType, Held), LowerErrorKind> {
    if let Some((lhs, rhs)) = join_parts(ctx, id, expr_arena) {
        let ty = emit_join(ctx, [lhs, rhs], expr_arena, out, temps)?;
        return Ok((ty, Held::New));
    }
    let id = unparenthesized(id, expr_arena);
    if let Some(read) = class_string_read(ctx, id, expr_arena) {
        // A class's string is read into a temporary.
        let temp = emit_class_string_read(ctx, read, out)?;
        return Ok((VbaType::String, Held::Kept(temp)));
    }
    if let Some(call) = string_call(ctx, id, expr_arena) {
        emit_string_call(ctx, id, call, expr_arena, out)?;
        return Ok((VbaType::String, Held::New));
    }
    let ty = ctx.module.types.get(&id.0).ok_or(LowerErrorKind::Unresolved)?.clone();
    emit_concat_operand(ctx, id, expr_arena, out)?;
    let held = match concat_operand_is_fresh(ctx.module, ctx.proc, id) {
        true => Held::New,
        false => Held::Borrowed,
    };
    Ok((ty, held))
}

/// The generic scalar assignment: the value is lowered coerced to the target's
/// type and stored into the target's local, parameter or module-variable slot.
fn lower_plain_assign(site: &AssignSite, out: &mut Code) -> Result<(), LowerErrorKind> {
    let ctx = site.ctx;
    let (value_id, expr_arena) = (site.value_id, site.expr_arena);
    let coerce_tag = site.variable().ok().and_then(|(_, ty)| conversion_tag(ty));

    let mut arena = NodeArena::new();
    let mut value_root = lower_expr(ctx, value_id, expr_arena, &mut arena)?;
    // A target without a type is refused by its store.
    if let Some(tag) = coerce_tag {
        value_root = coerce_assign_value(ctx, value_id, value_root, tag, &mut arena)?;
    }
    let value_is_fresh_string = value_is_fresh_string(ctx, value_id, expr_arena, &arena, value_root);

    let mut emitter = Emitter::new(&arena);
    // The assigned value is an rvalue: emit it in value context (2). This is the
    // context that selects the typed floating-point push forms (Double/Date push
    // 0xfa, Single push 0xf9); context 0 would fall to the untyped push (0xf6/0xf5).
    let on_fpu = emitter.emit_expr(value_root, 2) & 1 != 0;
    emit_target_store(site, &mut emitter, value_is_fresh_string, on_fpu)?;
    out.append(&emitter.into_code());
    Ok(())
}

/// A String target receives a *move* store (0x31, ctx 9) when the value is a
/// freshly-produced temp — a `&` concatenation, a numeric→String coercion (0x78),
/// `CStr` of another type (0x78 or 0x7c), or a class-member Property Get/field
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
    // Parentheses around a new string do not make a copy of it.
    let value_id = unparenthesized(value_id, expr_arena);
    let value_is_class_get_string = matches!(
        expr_arena.get(value_id),
        ExprNode::MemberAccess { base, .. } if member_access_base_is_class(ctx.module, *base)
    ) && matches!(ctx.module.types.get(&value_id.0), Some(VbaType::String));
    // A join is written with `&` or, between two strings, with `+`.
    arena.get(value_root).opcode() == i32::from(join_opcode())
        || matches!(arena.get(value_root).opcode(), 0x78 | 0x7c)
        || value_is_class_get_string
}

/// Append the typed store of the already-emitted value into the target slot.
fn emit_target_store(
    site: &AssignSite,
    emitter: &mut Emitter,
    value_is_fresh_string: bool,
    on_fpu: bool,
) -> Result<(), LowerErrorKind> {
    let (slot, ty) = site.variable()?;
    let sctx = store_ctx_of(ty, value_is_fresh_string)?;
    slot.store_with(site.ctx, sctx, on_fpu, emitter);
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
) -> Result<(), LowerErrorKind> {
    if lower_property_assign(ctx, target_id, value_id, true, expr_arena, out)? {
        return Ok(());
    }
    if let ExprNode::MemberAccess { base, bang, .. } = expr_arena.get(target_id) {
        let (base, bang) = (*base, *bang);
        if member_access_base_is_class(ctx.module, base) {
            return lower_class_field_set(ctx, base, target_id, bang, value_id, expr_arena, out);
        }
    }
    if super::set::lower_set_variable(ctx, target_id, value_id, expr_arena, out)? {
        return Ok(());
    }
    // What is left are class members as the source.
    if let Some((target_class, dest_off, _)) = plain_object_local(ctx, target_id, expr_arena) {
        return lower_set_class_get_to_specific_class_target(
            ctx, target_class, dest_off, value_id, expr_arena, out,
        );
    }
    // `Set x = o.P` where `x` is declared a plain `Object` (not a specific
    // class type): only the class-member-Get value shape is implemented for
    // this target kind (see `lower_set_from_class_get`); every other RHS
    // shape against an `Object`-typed target is rejected there.
    if let Some(dest_off) = object_typed_local(ctx, target_id, expr_arena) {
        return lower_set_from_class_get(ctx, dest_off, value_id, expr_arena, out);
    }
    Err(LowerErrorKind::UnsupportedNode)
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
            Some(ctx.local_slot(*local_idx).ok()?.frame_offset)
        }
        _ => None,
    }
}

/// The declared return type of the method `func` names on a class-typed `base`.
fn class_method_ret_type(ctx: &LowerCtx, base: NodeId, func: NodeId) -> Option<VbaType> {
    if !member_access_base_is_class(ctx.module, base) {
        return None;
    }
    ctx.module.class_member_slots.get(&func.0)?.method_ret_type.clone()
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
/// moving store (`0x19`) and a release (`0x1a`) — the same four-opcode tail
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
) -> Result<(), LowerErrorKind> {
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
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let (base, bang) = (*base, *bang);
    if bang || !member_access_base_is_class(ctx.module, base) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let field = resolve_class_field(ctx, base, value_id)?;
    if !field.is_object {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let get_slot = field.get_slot.ok_or(LowerErrorKind::UnsupportedNode)?;
    let frame_ctx = field.frame_ctx.ok_or(LowerErrorKind::UnsupportedType)?;
    let temp_off = ctx.take_temp(frame_ctx, true);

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
/// `Set`, not a plain `Assign` — followed by the moving store `0x19`.
///
/// Also handles `Set dest = o.Method(args)`, an Object-returning class
/// method call (not a bare Get): `lower_class_method_call` (`is_value =
/// true`) already reads the result temp back via the same `0x51` opcode
/// (see its own doc comment), so only the trailing moving store needs
/// adding here, same as the Get case.
fn lower_set_from_class_get(
    ctx: &LowerCtx,
    dest_off: i16,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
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
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let (base, bang) = (*base, *bang);
    if bang || !member_access_base_is_class(ctx.module, base) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    if !matches!(ctx.module.types.get(&value_id.0), Some(VbaType::Object)) {
        return Err(LowerErrorKind::UnsupportedType);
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
