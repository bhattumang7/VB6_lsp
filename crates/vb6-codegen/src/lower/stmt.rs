use crate::constants::Code;
use super::*;
use super::condition::{
    is_kept, lower_condition, lower_negated_condition, release, releasing, string_case_values,
};
use super::assign::*;
use super::decl::*;
use super::frame;
use super::expr::*;
use super::file_io::lower_file_io;
use super::intrinsics::*;
use super::variant_operators::{
    is_variant_value, store_variant_subject, variant_clause_test,
    emit_computed_string, lower_string_element_value, lower_string_or_variant_value, Transfer,
};


// ── Statement lowering ────────────────────────────────────────────────────────

pub(super) fn lower_block(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    match expr_arena.get(node_id) {
        ExprNode::Block { stmts } => {
            let ids: Vec<NodeId> = stmts.clone();
            for id in ids {
                lower_tracked_stmt(ctx, id, expr_arena, out)?;
            }
        }
        _ => lower_tracked_stmt(ctx, node_id, expr_arena, out)?,
    }
    Ok(())
}

/// Lower a statement, prefixing it with a line-table marker when the procedure
/// needs line tracking and the statement emits code. Declarations (`Dim`/`Const`)
/// and line labels emit no code and carry no marker; a numeric line label records
/// its byte offset as the position of the *next* statement's marker, which is why
/// the marker must be threaded here rather than inside the statement.
pub(super) fn lower_tracked_stmt(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let no_code = matches!(
        expr_arena.get(id),
        ExprNode::DimItem { .. } | ExprNode::Label { .. } | ExprNode::Block { .. }
    );
    if ctx.line_tracking && !no_code {
        ctx.line_markers.borrow_mut().push(out.len());
        out.extend_from_slice(&[0x00, 0x00]);
    }
    ctx.temps.borrow_mut().end_statement();
    let position = position::first_token(id, expr_arena, &ctx.module.node_spans);
    ctx.statement_position.set(position);
    let used_before_placed = ctx.used_before_placed.get();
    let result = lower_stmt(ctx, id, expr_arena, out);
    // The innermost statement at fault says where the error is.
    let early_use = !used_before_placed && ctx.used_before_placed.get();
    if (result.is_err() || early_use) && ctx.error_position.get().is_none() {
        ctx.error_position.set(Some(position));
    }
    result
}

/// Whether a procedure body needs the statement line-number table: it contains a
/// numeric line label, a `Resume`, or `On Error Resume Next` — the constructs that
/// require runtime line tracking (for `Erl` / `Resume`).
pub(super) fn proc_needs_line_tracking(body: NodeId, expr_arena: &ExprArena) -> bool {
    let mut found = false;
    fn walk(id: NodeId, expr_arena: &ExprArena, found: &mut bool) {
        if *found {
            return;
        }
        match expr_arena.get(id) {
            ExprNode::Label { target: LabelRef::Line(_) } => *found = true,
            ExprNode::Resume { .. } => *found = true,
            ExprNode::OnError { kind: OnErrorKind::ResumeNext } => *found = true,
            other => {
                let mut kids = Vec::new();
                other.for_each_child(&mut |c| kids.push(c));
                for c in kids {
                    walk(c, expr_arena, found);
                }
            }
        }
    }
    walk(body, expr_arena, &mut found);
    found
}

pub(super) fn lower_stmt(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    match expr_arena.get(node_id) {
        ExprNode::Assign { target, value } => {
            let (tgt, val) = (*target, *value);
            // A plain variable, named alone or through its module.
            let variable = match expr_arena.get(tgt) {
                ExprNode::NameRef { .. } => true,
                ExprNode::MemberAccess { .. } => ctx.names_module_variable(tgt),
                _ => false,
            };
            let to_string = variable && ctx.module.types.get(&tgt.0) == Some(&VbaType::String);
            ctx.string_receiver.set(to_string.then(|| unparenthesized(val, expr_arena)));
            let lowered = lower_assign(ctx, tgt, val, expr_arena, out);
            ctx.string_receiver.set(None);
            lowered
        }
        ExprNode::SetAssign { target, value } => {
            let (tgt, val) = (*target, *value);
            lower_set_assign(ctx, tgt, val, expr_arena, out)
        }
        ExprNode::DimItem { name, .. } => {
            let declared = ctx.proc.locals.iter().position(|local| local.sym_id == *name);
            ctx.place_local(declared.ok_or(LowerErrorKind::Unresolved)?)
        }
        ExprNode::Block { stmts } => {
            let ids: Vec<NodeId> = stmts.clone();
            for id in ids {
                lower_tracked_stmt(ctx, id, expr_arena, out)?;
            }
            Ok(())
        }
        ExprNode::If { cond, then_body, else_body } => {
            let (cond_id, then_id, else_id) = (*cond, *then_body, *else_body);
            lower_if(ctx, cond_id, then_id, else_id, expr_arena, out)
        }
        ExprNode::While { cond, body } => {
            let (cond_id, body_id) = (*cond, *body);
            lower_while(ctx, cond_id, body_id, expr_arena, out)
        }
        ExprNode::Do { kind, cond, body } => {
            let (kind, cond_id, body_id) = (*kind, *cond, *body);
            lower_do(ctx, kind, cond_id, body_id, expr_arena, out)
        }
        ExprNode::For { var, start, end, step, body, .. } => {
            let parts = ForParts {
                var_id: *var,
                start_id: *start,
                end_id: *end,
                step_id: *step,
                body_id: *body,
            };
            lower_for(ctx, &parts, expr_arena, out)
        }
        ExprNode::ForEach { var, collection, body, .. } => {
            let parts = ForEachParts { var_id: *var, collection_id: *collection, body_id: *body };
            lower_for_each(ctx, &parts, expr_arena, out)
        }
        ExprNode::SelectCase { subject, pre, cases } => {
            if !pre.is_empty() {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            let (subject_id, cases) = (*subject, cases.clone());
            lower_select(ctx, subject_id, &cases, expr_arena, out)
        }
        // A line label emits no code; it records the current byte offset as the
        // jump target for any `GoTo`/`Exit` referencing it.
        ExprNode::Label { target } => {
            frame::note_label(ctx, *target, ctx.statement_position.get());
            ctx.labels.borrow_mut().push((*target, out.len() as u16));
            Ok(())
        }
        // `GoTo label` = unconditional jump (0x1e) to the label's byte offset,
        // backpatched at proc end (the target may be a forward reference).
        ExprNode::GoTo { target } => {
            out.push(0x1e);
            push_label_patch(ctx, out, *target);
            Ok(())
        }
        ExprNode::ExitStmt { kind } => lower_exit(ctx, kind, out),
        ExprNode::MidAssign { byte_oriented, args, value, .. } => {
            lower_mid_assign(ctx, *byte_oriented, *args, *value, expr_arena, out)
        }
        // `LSet`/`RSet target = value` (range-copy assignment): load the value, load
        // the target, then the justify opcode — LSet 0x47, RSet 0xfe 0x1e.
        ExprNode::RangeAssign { right_justify, target, value } => {
            out.append(&lower_expr_to_bytes(ctx, *value, expr_arena)?);
            out.append(&lower_expr_to_bytes(ctx, *target, expr_arena)?);
            if *right_justify {
                out.extend_from_slice(&[0xfe, 0x1e]);
            } else {
                out.push(0x47);
            }
            out.push(0x00);
            out.push(0x00);
            Ok(())
        }
        // A member array (`ReDim udt.Field(n)`) has no lowering yet.
        ExprNode::ReDimItem { base: Some(_), .. } => Err(LowerErrorKind::UnsupportedNode),
        ExprNode::ReDimItem { name, bounds, preserve, base: None, .. } => {
            lower_redim(ctx, *name, *bounds, *preserve, expr_arena, out)
        }
        ExprNode::OnError { kind } => lower_on_error(ctx, kind, out),
        ExprNode::Resume { target } => lower_resume(ctx, target, out),
        ExprNode::CallStmt { callee, args } => {
            lower_call_stmt(ctx, *callee, *args, expr_arena, out)
        }
        // Implicit Sub call with parenthesised args as a statement: `Foo(5)`
        // (parses to a bare `Call` node), or a class-member call `o.Method(args)`
        // — statement-form call, result discarded.
        ExprNode::Call { func, args } => lower_call_expr_stmt(ctx, *func, *args, expr_arena, out),
        // Bare implicit Sub call with no arguments as a statement: `Foo`
        // (parses to a bare `NameRef`). Passing the node itself as the arg list
        // yields no arguments (it is not an ArgList).
        ExprNode::NameRef { .. } if resolves_to_proc(ctx, node_id) => {
            releasing(ctx, out, |out| {
                lower_call(ctx, node_id, node_id, false, expr_arena, out).map(|_| ())
            })
        }
        // `Module.Foo` with no arguments.
        ExprNode::MemberAccess { .. } if resolves_to_proc(ctx, node_id) => {
            releasing(ctx, out, |out| {
                lower_call(ctx, node_id, node_id, false, expr_arena, out).map(|_| ())
            })
        }
        // A class-member `Sub`/`Function` called as a bare statement with NO
        // arguments and no parens: `o.Ping` (result discarded) — the parser
        // returns the bare `MemberAccess` node directly for this shape
        // (`parse_ident_stmt`'s `args.is_empty()` fast path skips wrapping in
        // `CallStmt` entirely, unlike every other spelling above), so it
        // never reaches the `CallStmt`/`Call` arms. Passing the node itself
        // as the arg list (matching the bare-`Proc`-call convention just
        // above it) yields no arguments, since it is not an `ArgList`.
        ExprNode::MemberAccess { base, .. } if member_access_base_is_class(ctx.module, *base) => {
            let base = *base;
            lower_class_statement_call(ctx, base, node_id, node_id, ClassCallMode::STATEMENT, expr_arena, out)
        }
        // `Stop` — break to the debugger: escaped opcode 0xfc 0xc2.
        ExprNode::Stop => {
            out.extend_from_slice(&[0xfc, 0xc2]);
            Ok(())
        }
        // `End` — terminate the program: escaped opcode 0xfc 0xc8.
        ExprNode::EndStmt => {
            out.extend_from_slice(&[0xfc, 0xc8]);
            Ok(())
        }
        // `Return` — return from the most recent GoSub: escaped opcode 0xfc 0xc9.
        ExprNode::ReturnStmt => {
            out.extend_from_slice(&[0xfc, 0xc9]);
            Ok(())
        }
        // `Error number` — raise the given error: push the number (Long) then 0x45.
        ExprNode::ErrorStmt { expr } => {
            let expr_id = *expr;
            out.append(&lower_expr_to_bytes_coerced(ctx, expr_id, expr_arena, Some(8))?);
            out.push(0x45);
            Ok(())
        }
        ExprNode::Erase { vars } => lower_erase(ctx, vars, out),
        ExprNode::OnGo { is_gosub, expr, labels } => {
            lower_on_go(ctx, *is_gosub, *expr, labels, expr_arena, out)
        }
        // `GoSub label` — push a return address and jump: opcode 0xfd 0x0a + the
        // (backpatched) label byte offset.
        ExprNode::GoSub { target } => {
            out.extend_from_slice(&[0xfd, 0x0a]);
            push_label_patch(ctx, out, *target);
            Ok(())
        }
        ExprNode::FileIoStmt { .. } => lower_file_io(ctx, node_id, expr_arena, out),
        // `Debug.Print`/`Debug.Assert`/any other `Debug.X` statement:
        // VB6 strips the entire construct at compile time —
        // it emits no p-code, not even a no-op opcode — for both native
        // and p-code (`CompilationType=-1`) output alike. Nothing is emitted for
        // anything in it, including its argument expressions, even ones with
        // side effects.
        ExprNode::DebugPrint { .. } | ExprNode::DebugAssert { .. } => Ok(()),
        _ => Err(LowerErrorKind::UnsupportedNode),
    }
}

/// Emit a 2-byte placeholder and record it for backpatching to `target`'s
/// byte offset at procedure end.
fn push_label_patch(ctx: &LowerCtx, out: &mut Code, target: LabelRef) {
    let position = ctx.statement_position.get();
    frame::note_label(ctx, target, position);
    let patch = out.len();
    out.extend_from_slice(&[0x00, 0x00]);
    ctx.goto_patches.borrow_mut().push((target, patch, position));
}

/// Whether `id` was resolved to a procedure of a module.
fn resolves_to_proc(ctx: &LowerCtx, id: NodeId) -> bool {
    names_procedure(ctx.module.resolutions.get(&id.0))
}

/// The base of `id` when it is a member access whose base is a class object.
fn class_member_access_base(ctx: &LowerCtx, expr_arena: &ExprArena, id: NodeId) -> Option<NodeId> {
    match expr_arena.get(id) {
        ExprNode::MemberAccess { base, .. } if member_access_base_is_class(ctx.module, *base) => {
            Some(*base)
        }
        _ => None,
    }
}

/// `Exit For`/`Exit Do` jumps past the end of the innermost loop of that kind,
/// backpatched when the loop finishes; leaving a `For Each` names its state
/// instead. `Exit Sub`/`Exit Function`/`Exit Property` = the instruction that
/// leaves the procedure.
fn lower_exit(ctx: &LowerCtx, kind: &ExitKind, out: &mut Code) -> Result<(), LowerErrorKind> {
    match kind {
        ExitKind::For => exit_loop(ctx, LoopKind::For, out),
        ExitKind::Do => exit_loop(ctx, LoopKind::Do, out),
        ExitKind::Sub | ExitKind::Function | ExitKind::Property => {
            out.extend_from_slice(&ctx.exit);
            Ok(())
        }
    }
}

fn exit_loop(ctx: &LowerCtx, kind: LoopKind, out: &mut Code) -> Result<(), LowerErrorKind> {
    let mut loops = ctx.loops.borrow_mut();
    let scope = loops
        .iter_mut()
        .rev()
        .find(|scope| scope.kind == kind)
        .ok_or(LowerErrorKind::UnsupportedNode)?;
    let patch = match &scope.leave {
        Some(leave) => {
            out.append(leave);
            out.extend_from_slice(&[0, 0]);
            out.len() - 2
        }
        None => emit_branch_placeholder(out, 0x1e),
    };
    scope.exits.push(patch);
    Ok(())
}

/// `Mid(s, start[, len]) = value`: LdAddr the target string, push start and
/// (optional) len as Long, push the replacement string, then the Mid opcode
/// 0x4f. (The byte-oriented `MidB` / `$` spellings are gated.)
fn lower_mid_assign(
    ctx: &LowerCtx,
    byte_oriented: bool,
    args: NodeId,
    value: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let arg_ids = match expr_arena.get(args) {
        ExprNode::ArgList { args } => args.clone(),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    if arg_ids.len() < 2 {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let s_off = match ctx.module.resolutions.get(&arg_ids[0].0) {
        Some(NameResolution::Local { local_idx, .. }) => ctx.local_slot(*local_idx)?.frame_offset,
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    out.push(0x04);
    out.extend_from_slice(&s_off.to_le_bytes());
    out.append(&lower_expr_to_bytes_coerced(ctx, arg_ids[1], expr_arena, Some(8))?);
    if arg_ids.len() >= 3 {
        out.append(&lower_expr_to_bytes_coerced(ctx, arg_ids[2], expr_arena, Some(8))?);
    }
    out.append(&lower_expr_to_bytes(ctx, value, expr_arena)?);
    // Character-oriented Mid/Mid$ use opcode 0x4f; the byte-oriented MidB
    // family uses the escaped opcode 0xfc 0xbe. The `$` spelling does not
    // change the opcode.
    if byte_oriented {
        out.extend_from_slice(&[0xfc, 0xbe]);
    } else {
        out.push(0x4f);
    }
    out.extend_from_slice(&[0x00, 0x00]);
    Ok(())
}

/// The dynamic array a `ReDim` names, with its element's VARTYPE and size. The
/// name is a local's, else a parameter's, else a variable of the module.
fn redim_target(
    ctx: &LowerCtx,
    name: u32,
) -> Result<(super::assign::Slot, u16, u16), LowerErrorKind> {
    let resolution = if let Some(local_idx) = ctx.proc.locals.iter().position(|v| v.sym_id == name)
    {
        // An array declared by the `ReDim` itself (or declared only further
        // down) has no frame layout yet.
        if !ctx.is_placed(local_idx) {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        NameResolution::Local { proc_idx: 0, local_idx }
    } else if let Some(param_idx) = ctx.proc.params.iter().position(|p| p.sym_id == name) {
        NameResolution::Param { proc_idx: 0, param_idx }
    } else {
        let var_idx = ctx
            .module
            .module_vars
            .iter()
            .position(|v| v.sym_id == name)
            .ok_or(LowerErrorKind::Unresolved)?;
        if ctx.class.is_some() {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        NameResolution::ModuleVar(var_idx)
    };
    let (slot, VbaType::Array(element)) = super::assign::variable_slot(ctx, &resolution)? else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    // An array of declared size cannot be given new bounds.
    if super::element::declared_dimensions(ctx, &resolution).is_some() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let (vartype, size) = match **element {
        VbaType::Long => (3, 4),
        VbaType::Integer => (2, 2),
        VbaType::Double => (5, 8),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    Ok((slot, vartype, size))
}

/// `ReDim a(bounds)`: each dimension's lower and upper bound (Long), the
/// array's address, then the ReDim opcode (0xfe 0x8e, or 0xfe 0x8f to keep the
/// elements) followed by dim-count, element VARTYPE, element size and flags.
fn lower_redim(
    ctx: &LowerCtx,
    name: u32,
    bounds: Option<NodeId>,
    preserve: bool,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let (slot, vartype, size) = redim_target(ctx, name)?;
    let bounds_id = bounds.ok_or(LowerErrorKind::UnsupportedNode)?;
    let dim_ids = match expr_arena.get(bounds_id) {
        ExprNode::ArgList { args } => args.clone(),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    for &d in &dim_ids {
        lower_redim_dimension(ctx, d, expr_arena, out)?;
    }
    slot.emit_address(ctx, out);
    out.push(0xfe);
    out.push(if preserve { 0x8f } else { 0x8e });
    out.extend_from_slice(&(dim_ids.len() as u16).to_le_bytes());
    out.extend_from_slice(&vartype.to_le_bytes());
    out.extend_from_slice(&size.to_le_bytes());
    out.extend_from_slice(&0x80u16.to_le_bytes());
    Ok(())
}

/// Push one `ReDim` dimension's bounds; every dimension takes both.
fn lower_redim_dimension(
    ctx: &LowerCtx,
    dim: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if let ExprNode::RangeTo { lo, hi } = expr_arena.get(dim) {
        out.append(&lower_expr_to_bytes_coerced(ctx, *lo, expr_arena, Some(8))?);
        out.append(&lower_expr_to_bytes_coerced(ctx, *hi, expr_arena, Some(8))?);
        return Ok(());
    }
    // A bare upper bound under `Option Base 1` is not implemented.
    let base_one = (0..expr_arena.len() as u32)
        .any(|i| matches!(expr_arena.get(NodeId(i)), ExprNode::OptionBase { value: 1 }));
    if base_one {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    out.extend_from_slice(&[0xf5, 0x00, 0x00, 0x00, 0x00]);
    out.append(&lower_expr_to_bytes_coerced(ctx, dim, expr_arena, Some(8))?);
    Ok(())
}

/// `On Error GoTo label` = opcode 0x4b + the (backpatched) label offset.
/// The other forms are the same opcode with a fixed target: `GoTo 0` (disable
/// the handler) 0xfffe, `GoTo -1` (clear the active error) 0, `Resume Next`
/// 0xffff (which makes the procedure need the line-number table).
fn lower_on_error(ctx: &LowerCtx, kind: &OnErrorKind, out: &mut Code) -> Result<(), LowerErrorKind> {
    match kind {
        OnErrorKind::Goto(target) => {
            out.push(0x4b);
            push_label_patch(ctx, out, *target);
            Ok(())
        }
        OnErrorKind::ClearError => {
            out.push(0x4b);
            out.extend_from_slice(&0_u16.to_le_bytes());
            Ok(())
        }
        OnErrorKind::Disable => {
            out.push(0x4b);
            out.extend_from_slice(&0xfffe_u16.to_le_bytes());
            Ok(())
        }
        OnErrorKind::ResumeNext => {
            out.push(0x4b);
            out.extend_from_slice(&0xffff_u16.to_le_bytes());
            Ok(())
        }
    }
}

/// `Resume` / `Resume Next` / `Resume label`: opcode 0xfd 0x0c + target.
/// Retry (`Resume`, `Resume 0`) = sentinel 0xfffe; `Resume Next` = 0xffff; a label/line
/// target is the (backpatched) byte offset.
fn lower_resume(ctx: &LowerCtx, target: &ResumeTarget, out: &mut Code) -> Result<(), LowerErrorKind> {
    out.extend_from_slice(&[0xfd, 0x0c]);
    match target {
        ResumeTarget::Retry | ResumeTarget::At(LabelRef::Line(0)) => {
            out.extend_from_slice(&0xfffe_u16.to_le_bytes())
        }
        ResumeTarget::Next => out.extend_from_slice(&0xffff_u16.to_le_bytes()),
        ResumeTarget::At(lref) => push_label_patch(ctx, out, *lref),
    }
    Ok(())
}

/// `Call Foo(args)` — an intra-module Sub call (or a Function call whose
/// result is discarded): statement-form call opcode 0x0a. `Call Foo(5)`
/// parses the arguments into a `Call` expression at `callee`; `Call Foo`
/// keeps the callee and (statement) arg list separate.
fn lower_call_stmt(
    ctx: &LowerCtx,
    callee: NodeId,
    args: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let (callee_ref, args_ref) = match expr_arena.get(callee) {
        ExprNode::Call { func, args: inner } => (*func, *inner),
        _ => (callee, args),
    };
    if let Some(base) = class_member_access_base(ctx, expr_arena, callee_ref) {
        return lower_class_statement_call(ctx, base, callee_ref, args_ref, ClassCallMode::STATEMENT, expr_arena, out);
    }
    releasing(ctx, out, |out| {
        lower_call(ctx, callee_ref, args_ref, false, expr_arena, out).map(|_| ())
    })
}

/// A class member called as a statement. An array lock taken for an argument is
/// undone after the call; a string made for one is not implemented.
fn lower_class_statement_call(
    ctx: &LowerCtx,
    base: NodeId,
    func: NodeId,
    args: NodeId,
    mode: ClassCallMode,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    releasing(ctx, out, |out| {
        lower_class_method_call(ctx, base, func, args, mode, expr_arena, out)?;
        if ctx.listed_releases() != 0 {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        Ok(())
    })
}

/// `o.Method(x)` as a statement passes a copy of `x`, which is not implemented
/// for a `ByRef` parameter of a class's method.
fn refuse_bracketed_byref(
    ctx: &LowerCtx,
    func: NodeId,
    args: NodeId,
    expr_arena: &ExprArena,
) -> Result<(), LowerErrorKind> {
    let by_ref = ctx
        .module
        .class_member_slots
        .get(&func.0)
        .and_then(|member| member.method_params.first())
        .is_some_and(|&(_, by_val)| !by_val);
    match expr_arena.get(args) {
        ExprNode::ArgList { args } if args.len() == 1 && by_ref => {
            if matches!(expr_arena.get(args[0]), ExprNode::NameRef { .. }) {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            Ok(())
        }
        _ => Ok(()),
    }
}

/// A bare `Call` expression used as a statement: an intra-module `Sub`/
/// `Function` call, or a class-member `Sub`/`Function` call with parenthesised
/// arguments (`o.Method(args)`); the result is discarded.
fn lower_call_expr_stmt(
    ctx: &LowerCtx,
    func: NodeId,
    args: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if resolves_to_proc(ctx, func) {
        // Brackets written by the statement itself pass a copy.
        return releasing(ctx, out, |out| {
            lower_call_with(ctx, func, args, false, true, expr_arena, out).map(|_| ())
        });
    }
    match class_member_access_base(ctx, expr_arena, func) {
        Some(base) => {
            refuse_bracketed_byref(ctx, func, args, expr_arena)?;
            let mode = ClassCallMode { copy_args: true, ..ClassCallMode::STATEMENT };
            lower_class_statement_call(ctx, base, func, args, mode, expr_arena, out)
        }
        None => Err(LowerErrorKind::UnsupportedNode),
    }
}

/// `Erase var1[, var2...]`: each array's address, then the erase opcode. A
/// dynamic array is freed. An array of declared size is reinitialized in place:
/// its address goes into a temporary, whose address the erase takes.
///
/// Arrays of records, objects and fixed-length strings are refused, as is a
/// second array of declared size in one statement and a variable of a class.
fn lower_erase(ctx: &LowerCtx, vars: &[NodeId], out: &mut Code) -> Result<(), LowerErrorKind> {
    let mut held_fixed_array = false;
    for &v in vars {
        let resolution = ctx.module.resolutions.get(&v.0).ok_or(LowerErrorKind::Unresolved)?;
        let (slot, VbaType::Array(element)) = super::assign::variable_slot(ctx, resolution)? else {
            return Err(LowerErrorKind::UnsupportedNode);
        };
        if !is_plain_element(element)
            || super::element::fixed_string_length(ctx, resolution).is_some()
        {
            return Err(LowerErrorKind::UnsupportedType);
        }
        if ctx.class.is_some() && matches!(slot, super::assign::Slot::Module(_)) {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        slot.emit_address(ctx, out);
        if super::element::declared_dimensions(ctx, resolution).is_some() {
            if std::mem::replace(&mut held_fixed_array, true) {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            out.push(0x59);
            out.extend_from_slice(&ctx.take_temp(2, false).to_le_bytes());
        }
        out.push(0x5a);
    }
    Ok(())
}

/// Whether erasing an array of `element` needs no description of the type.
fn is_plain_element(element: &VbaType) -> bool {
    matches!(
        element,
        VbaType::Byte
            | VbaType::Boolean
            | VbaType::Integer
            | VbaType::Long
            | VbaType::Single
            | VbaType::Double
            | VbaType::Currency
            | VbaType::Date
            | VbaType::String
            | VbaType::Variant
    )
}

/// `On expr GoTo/GoSub label-list`: emit the selector coerced to Integer,
/// then the dispatch opcode (0xfe 0x96 GoTo / 0xfe 0x95 GoSub), the table
/// byte length (labels * 2), then one 2-byte (backpatched) offset per label.
fn lower_on_go(
    ctx: &LowerCtx,
    is_gosub: bool,
    expr: NodeId,
    labels: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let mut arena = NodeArena::new();
    let root = lower_expr(ctx, expr, expr_arena, &mut arena)?;
    // The selector is converted to Integer (e.g. Long selector → 0xe4).
    let root = coerce_assign_value(ctx, expr, root, 6, &mut arena)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(root, 2);
    out.append(&emitter.into_code());
    out.push(0xfe);
    out.push(if is_gosub { 0x95 } else { 0x96 });
    out.extend_from_slice(&((labels.len() * 2) as u16).to_le_bytes());
    for &lbl in labels {
        let target = match expr_arena.get(lbl) {
            ExprNode::JumpTarget { target } => *target,
            _ => return Err(LowerErrorKind::UnsupportedNode),
        };
        push_label_patch(ctx, out, target);
    }
    Ok(())
}

// ── Control-flow helpers ──────────────────────────────────────────────────────

/// Emit the expression for `node_id` to a scratch byte vector and return it.
pub(super) fn lower_expr_to_bytes(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let mut arena = NodeArena::new();
    let root = lower_expr(ctx, node_id, expr_arena, &mut arena)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(root, 1);
    Ok(emitter.into_code())
}

/// Emit a 2-byte LE placeholder at the current position; return the patch offset.
pub(super) fn emit_branch_placeholder(out: &mut Code, opcode: u8) -> usize {
    out.push(opcode);
    let patch = out.len();
    out.push(0x00);
    out.push(0x00);
    patch
}

/// Backpatch a 2-byte LE u16 at the given byte offset with the given value.
pub(super) fn patch_u16(out: &mut Code, patch: usize, value: u16) {
    out[patch..patch + 2].copy_from_slice(&value.to_le_bytes());
}

/// Backpatch the 2-byte LE u16 at `patch` with the current end-of-output offset.
pub(super) fn patch_to_here(out: &mut Code, patch: usize) {
    let here = out.len() as u16;
    patch_u16(out, patch, here);
}

/// `If cond Then then_body [Else else_body] End If`
///
/// Opcode layout:
///   <cond bytes>
///   0x1c [2-byte LE absolute offset to else_body or end]   ; BranchFalse
///   <then_body bytes>
///   [0x1e [2-byte LE absolute offset to end]               ; Jump (only when else present)
///   <else_body bytes>]
pub(super) fn lower_if(
    ctx: &LowerCtx,
    cond_id: NodeId,
    then_id: NodeId,
    else_id: Option<NodeId>,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    lower_condition(ctx, cond_id, expr_arena, out)?;

    // BranchFalse — opcode 0x1c + 2-byte absolute target (patched below)
    let branch_false_patch = emit_branch_placeholder(out, 0x1c);

    lower_block(ctx, then_id, expr_arena, out)?;

    if let Some(e_id) = else_id {
        // Jump over else — opcode 0x1e + 2-byte absolute target
        let jump_patch = emit_branch_placeholder(out, 0x1e);

        // BranchFalse target = start of else body
        patch_to_here(out, branch_false_patch);

        lower_block(ctx, e_id, expr_arena, out)?;

        // Jump target = end
        patch_to_here(out, jump_patch);
    } else {
        // BranchFalse target = end of If block
        patch_to_here(out, branch_false_patch);
    }

    Ok(())
}

/// `While cond ... Wend`  and  `Do While cond ... Loop`
///
/// Opcode layout:
///   [loop_start:]
///   <cond bytes>
///   0x1c [2-byte LE absolute offset to past loop]   ; BranchFalse
///   <body bytes>
///   0x1e [2-byte LE loop_start]                     ; Jump back
pub(super) fn lower_while(
    ctx: &LowerCtx,
    cond_id: NodeId,
    body_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let loop_start = out.len() as u16;

    lower_condition(ctx, cond_id, expr_arena, out)?;

    let branch_false_patch = emit_branch_placeholder(out, 0x1c);

    lower_block(ctx, body_id, expr_arena, out)?;

    // Unconditional jump back to loop start
    out.push(0x1e);
    out.extend_from_slice(&loop_start.to_le_bytes());

    // BranchFalse target = past end of jump instruction (current position)
    patch_to_here(out, branch_false_patch);

    Ok(())
}

/// `Do [While/Until cond] ... Loop [While/Until cond]`
///
/// Opcode layout variants:
///
///   PreWhile:  [start:] cond BranchFalse[end] body Jump[start]
///   PreUntil:  [start:] !cond BranchFalse[end] body Jump[start]
///   PostWhile: [start:] body cond BranchTrue[start]
///   PostUntil: [start:] body !cond BranchTrue[start]
///   Inf:       [start:] body Jump[start]
///
/// The negated comparison operator. A comparison is negated by comparing the
/// other way (`Until a > 9` is `While a <= 9`).
pub(super) fn negate_comparison(op: BinOpKind) -> Option<BinOpKind> {
    Some(match op {
        BinOpKind::Eq => BinOpKind::Ne,
        BinOpKind::Ne => BinOpKind::Eq,
        BinOpKind::Lt => BinOpKind::Ge,
        BinOpKind::Ge => BinOpKind::Lt,
        BinOpKind::Gt => BinOpKind::Le,
        BinOpKind::Le => BinOpKind::Gt,
        _ => return None,
    })
}

pub(super) fn lower_do(
    ctx: &LowerCtx,
    kind: DoKind,
    cond_id: Option<NodeId>,
    body_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    // Open an Exit-Do patch scope; every `Exit Do` in the body is backpatched to
    // the loop-end offset (the byte just past the loop's back-branch).
    ctx.loops.borrow_mut().push(LoopScope::new(LoopKind::Do, None));
    let result = lower_do_inner(ctx, kind, cond_id, body_id, expr_arena, out);
    let exits = ctx.loops.borrow_mut().pop().map(|scope| scope.exits).unwrap_or_default();
    let end = out.len() as u16;
    for patch in exits {
        out[patch..patch + 2].copy_from_slice(&end.to_le_bytes());
    }
    result
}

pub(super) fn lower_do_inner(
    ctx: &LowerCtx,
    kind: DoKind,
    cond_id: Option<NodeId>,
    body_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    match kind {
        DoKind::PreWhile => {
            // Same structure as While/Wend
            let cond = cond_id.ok_or(LowerErrorKind::UnsupportedNode)?;
            lower_while(ctx, cond, body_id, expr_arena, out)
        }
        DoKind::PreUntil => {
            let cond = cond_id.ok_or(LowerErrorKind::UnsupportedNode)?;
            let loop_start = out.len() as u16;

            // `Do Until cond` is `Do While Not cond`.
            lower_negated_condition(ctx, cond, expr_arena, out)?;
            let branch_false_patch = emit_branch_placeholder(out, 0x1c);
            lower_block(ctx, body_id, expr_arena, out)?;
            out.push(0x1e);
            out.extend_from_slice(&loop_start.to_le_bytes());
            patch_to_here(out, branch_false_patch);
            Ok(())
        }
        DoKind::PostWhile => {
            let cond = cond_id.ok_or(LowerErrorKind::UnsupportedNode)?;
            let loop_start = out.len() as u16;

            lower_block(ctx, body_id, expr_arena, out)?;
            // The condition is a statement of its own.
            ctx.temps.borrow_mut().end_statement();

            lower_condition(ctx, cond, expr_arena, out)?;

            // BranchTrue back to start — "Loop While" continues when true
            out.push(0x1d);
            out.extend_from_slice(&loop_start.to_le_bytes());
            Ok(())
        }
        DoKind::PostUntil => {
            let cond = cond_id.ok_or(LowerErrorKind::UnsupportedNode)?;
            let loop_start = out.len() as u16;

            lower_block(ctx, body_id, expr_arena, out)?;
            // The condition is a statement of its own.
            ctx.temps.borrow_mut().end_statement();

            // `Loop Until cond` is `Loop While Not cond`.
            lower_negated_condition(ctx, cond, expr_arena, out)?;
            out.push(0x1d);
            out.extend_from_slice(&loop_start.to_le_bytes());
            Ok(())
        }
        DoKind::Inf => {
            let loop_start = out.len() as u16;
            lower_block(ctx, body_id, expr_arena, out)?;
            out.push(0x1e);
            out.extend_from_slice(&loop_start.to_le_bytes());
            Ok(())
        }
    }
}

/// Emit a converted value pushed as a statement's operand.
pub(super) fn lower_expr_to_bytes_coerced(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
    coerce_tag: Option<u16>,
) -> Result<Code, LowerErrorKind> {
    Ok(lower_converted(ctx, node_id, expr_arena, coerce_tag, 1)?.0)
}

/// Emit an expression converted to `coerce_tag`, in usage `context`; also
/// tells whether a floating-point value was left on the floating-point stack.
pub(super) fn lower_converted(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
    coerce_tag: Option<u16>,
    context: u32,
) -> Result<(Code, bool), LowerErrorKind> {
    let mut arena = NodeArena::new();
    let mut root = lower_expr_coerced(ctx, node_id, expr_arena, &mut arena, coerce_tag)?;
    if let Some(tag) = coerce_tag {
        root = coerce_assign_value(ctx, node_id, root, tag, &mut arena)?;
    }
    let mut emitter = Emitter::new(&arena);
    let on_fpu = emitter.emit_expr(root, context) & 1 != 0;
    Ok((emitter.into_code(), on_fpu))
}

/// The child nodes of a `For` statement.
#[derive(Clone, Copy)]
pub(super) struct ForParts {
    pub(super) var_id: NodeId,
    pub(super) start_id: NodeId,
    pub(super) end_id: NodeId,
    pub(super) step_id: Option<NodeId>,
    pub(super) body_id: NodeId,
}

/// The type class that selects a `For` loop's instructions, or `None` for a type
/// that cannot count.
fn for_counter_class(ty: &VbaType) -> Option<usize> {
    Some(match ty {
        VbaType::Byte => 0,
        VbaType::Integer => 1,
        VbaType::Long => 2,
        VbaType::Single => 3,
        VbaType::Double | VbaType::Date => 4,
        VbaType::Currency => 5,
        VbaType::Variant => 6,
        _ => return None,
    })
}

/// A start, limit or step value converted to the counter's type.
fn lower_for_value(
    ctx: &LowerCtx,
    value_id: NodeId,
    tag: u16,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let mut arena = NodeArena::new();
    let root = lower_expr(ctx, value_id, expr_arena, &mut arena)?;
    let root = coerce_assign_value(ctx, value_id, root, tag, &mut arena)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(root, 2);
    Ok(emitter.into_code())
}

/// The start, limit and step of a `Variant` counter. A `Variant` variable is
/// pushed as it is; any other value is placed in a temporary. The temporaries
/// are created for the step, then the limit, then the start; a loop without
/// `Step` still creates the one for its implied step.
fn lower_for_variant_values(
    ctx: &LowerCtx,
    parts: &ForParts,
    expr_arena: &ExprArena,
) -> Result<(Code, Code, Option<Code>), LowerErrorKind> {
    let variable = |id: NodeId| -> Option<Slot> {
        if !ctx.is_variable_name(expr_arena, id) {
            return None;
        }
        match variable_slot(ctx, ctx.module.resolutions.get(&id.0)?) {
            // A `ByRef` value is first copied through its reference.
            Ok((slot, VbaType::Variant)) if !matches!(slot, Slot::ByRef(_)) => Some(slot),
            _ => None,
        }
    };
    let temporary = |id: Option<NodeId>| match id.and_then(variable) {
        Some(_) => None,
        None => Some(ctx.take_temp(10, false)),
    };
    let step_temp = temporary(parts.step_id);
    let limit_temp = temporary(Some(parts.end_id));
    let start_temp = temporary(Some(parts.start_id));
    let value = |id: NodeId, temp: Option<i16>| -> Result<Code, LowerErrorKind> {
        let mut code = Code::default();
        match (variable(id), temp) {
            (Some(slot), _) => slot.emit_value(ctx, 10, &mut code),
            (None, Some(temp)) => emit_variant_temp_init(ctx, id, temp, expr_arena, &mut code)?,
            (None, None) => return Err(LowerErrorKind::UnsupportedNode),
        }
        Ok(code)
    };
    let start = value(parts.start_id, start_temp)?;
    let limit = value(parts.end_id, limit_temp)?;
    let step = parts.step_id.map(|id| value(id, step_temp)).transpose()?;
    Ok((start, limit, step))
}

/// `For var = start To end [Step step] ... Next`
///
/// The start value, the counter's address, the limit and the step are pushed,
/// then the loop is entered; `Next` pushes the counter's address again. Each
/// loop holds a temporary for the limit and one for the step, and the
/// instructions name the second.
pub(super) fn lower_for(
    ctx: &LowerCtx,
    parts: &ForParts,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let ForParts { var_id, start_id, end_id, step_id, body_id } = *parts;
    let resolution = ctx
        .module
        .resolutions
        .get(&var_id.0)
        .ok_or(LowerErrorKind::Unresolved)?;
    let (counter, ty) = variable_slot(ctx, resolution)?;
    let class = for_counter_class(ty).ok_or(LowerErrorKind::UnsupportedType)?;
    let frame_ctx = type_ctx(ty).ok_or(LowerErrorKind::UnsupportedType)?;

    let (start, limit, step) = if *ty == VbaType::Variant {
        lower_for_variant_values(ctx, parts, expr_arena)?
    } else {
        let tag = vba_type_to_node_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?;
        (
            lower_for_value(ctx, start_id, tag, expr_arena)?,
            lower_for_value(ctx, end_id, tag, expr_arena)?,
            step_id.map(|id| lower_for_value(ctx, id, tag, expr_arena)).transpose()?,
        )
    };

    let temporary = {
        let mut temps = ctx.temps.borrow_mut();
        temps.hold(frame_ctx);
        temps.hold(frame_ctx)
    };
    let has_step = step_id.is_some();

    out.append(&start);
    counter.emit_address(ctx, out);
    out.append(&limit);
    if let Some(step) = step {
        out.append(&step);
    }

    let arena = NodeArena::new();
    let mut emitter = Emitter::new(&arena);
    emitter.emit_for_init(class, has_step, temporary);
    out.append(&emitter.into_code());
    let exit_patch = out.len();
    out.extend_from_slice(&[0, 0]);

    let body_start = out.len() as u16;

    // Open an Exit-For patch scope for this loop's body.
    ctx.loops.borrow_mut().push(LoopScope::new(LoopKind::For, None));
    lower_block(ctx, body_id, expr_arena, out)?;

    counter.emit_address(ctx, out);
    let mut emitter = Emitter::new(&arena);
    emitter.emit_for_next(class, has_step, temporary);
    out.append(&emitter.into_code());
    out.extend_from_slice(&body_start.to_le_bytes());

    ctx.end_loop(exit_patch, out);

    Ok(())
}

/// Emit one `Case` clause's comparison against the subject temp, producing a
/// boolean on the stack: a bare value uses `=`; `lo To hi` uses the range test
/// of the subject's type; `Is <op> <expr>` uses that operator's comparison.
pub(super) fn emit_clause_test(
    ctx: &LowerCtx,
    clause_id: NodeId,
    subj_tag: u16,
    conv_tag: u16,
    lctx: usize,
    temp_offset: i16,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    if vba_type_to_node_tag(&VbaType::Variant) == Some(subj_tag) {
        return variant_clause_test(ctx, clause_id, temp_offset, expr_arena);
    }
    let mut arena = NodeArena::new();
    let temp_load = build_frame_load_node(&mut arena, 0x74, subj_tag, lctx, temp_offset);
    let string = vba_type_to_node_tag(&VbaType::String) == Some(subj_tag);
    // Every value of a `Case` is converted to the subject's type.
    let value = |id: NodeId, arena: &mut NodeArena| -> Result<NodeRef, LowerErrorKind> {
        // A number made from a string that has to be kept is not implemented.
        if is_kept(ctx, id, expr_arena) {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        let root = lower_expr(ctx, id, expr_arena, arena)?;
        let source = ctx.module.types.get(&id.0).and_then(conversion_tag);
        match source {
            Some(source) if coerce::has_precision(conv_tag) && coerce::is_floating(source) => {
                coerce::compared_float(ctx, id, root, source, conv_tag, expr_arena, arena)
            }
            _ => coerce_assign_value(ctx, id, root, conv_tag, arena),
        }
    };
    let values = |ids: &[NodeId], arena: &mut NodeArena| {
        if string {
            string_case_values(ctx, ids, expr_arena, arena)
        } else {
            ids.iter().map(|&id| value(id, arena)).collect::<Result<Vec<_>, _>>()
        }
    };
    match expr_arena.get(clause_id) {
        ExprNode::RangeTo { lo, hi } => {
            let ends = values(&[*lo, *hi], &mut arena)?;
            let mut em = Emitter::new(&arena);
            em.emit_expr(temp_load, 2);
            for end in ends {
                em.emit_expr(end, 2);
            }
            em.emit_range_test(subj_tag, ctx.compares_text() && matches!(subj_tag, 0xf | 0x10));
            Ok(em.into_code())
        }
        ExprNode::CaseIs { op, rhs } => {
            let rhs_r = values(&[*rhs], &mut arena)?[0];
            let opcode = binop_node_opcode(*op).ok_or(LowerErrorKind::UnsupportedNode)?;
            let cmp = ctx.alloc_comparison(&mut arena, opcode, 0, temp_load, rhs_r);
            let mut em = Emitter::new(&arena);
            em.emit_expr(cmp, 2);
            Ok(em.into_code())
        }
        _ => {
            let v = values(&[clause_id], &mut arena)?[0];
            let eq = ctx.alloc_comparison(&mut arena, 0x26, 0, temp_load, v);
            let mut em = Emitter::new(&arena);
            em.emit_expr(eq, 2);
            Ok(em.into_code())
        }
    }
}

/// `Select Case subject ... End Select`. VB6 evaluates the subject once into a
/// hidden temp slot, then for each `Case` loads the temp, compares it (`=`)
/// against the case value, and branches past the body (BranchFalse) when not
/// equal. Each matched body jumps to the Select end; `Case Else` falls through.
pub(super) fn lower_select(
    ctx: &LowerCtx,
    subject_id: NodeId,
    cases: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let subj_ty = ctx
        .module
        .types
        .get(&subject_id.0)
        .ok_or(LowerErrorKind::Unresolved)?;
    // An object subject is read through its default member, which has no
    // lowering yet.
    if matches!(subj_ty, VbaType::Object) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    // A join of `Variant`s is one too, whatever its recorded type.
    let subj_ty = if is_variant_value(ctx, subject_id, expr_arena) { &VbaType::Variant } else { subj_ty };
    let subj_tag = vba_type_to_node_tag(subj_ty).ok_or(LowerErrorKind::UnsupportedType)?;
    let subj_frame = crate::bridge::type_ctx(subj_ty).ok_or(LowerErrorKind::UnsupportedType)?;
    // A `Variant` is held and compared through its address.
    let lctx = match subj_ty {
        VbaType::Variant => 0,
        _ => load_store_ctx(subj_ty).ok_or(LowerErrorKind::UnsupportedType)?,
    };

    // Evaluate the subject once and store it to the hidden temp, which is
    // taken after what evaluating it needs.
    let temp_offset = if *subj_ty == VbaType::Variant {
        store_variant_subject(ctx, subject_id, subj_frame, expr_arena, out)?
    } else {
        store_select_subject(ctx, subject_id, subj_frame, lctx, expr_arena, out)?
    };

    let conv = conversion_tag(subj_ty).ok_or(LowerErrorKind::UnsupportedType)?;
    let subject = SelectSubject { tag: subj_tag, conv, lctx, temp_offset };
    let mut end_patches = Vec::new();
    let case_count = cases.len();
    for (case_idx, &case_id) in cases.iter().enumerate() {
        let is_last = case_idx + 1 == case_count;
        if let Some(end_patch) = lower_select_case(ctx, case_id, &subject, is_last, expr_arena, out)? {
            end_patches.push(end_patch);
        }
    }
    let end = out.len() as u16;
    for patch in end_patches {
        patch_u16(out, patch, end);
    }
    Ok(())
}

/// Evaluate a `Select Case` subject into the temporary it is held in, then
/// release the strings made on the way.
fn store_select_subject(
    ctx: &LowerCtx,
    id: NodeId,
    subj_frame: usize,
    lctx: usize,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<i16, LowerErrorKind> {
    let id = unparenthesized(id, expr_arena);
    let mut offset = 0;
    releasing(ctx, out, |out| {
        if let Some((base, access)) = class_string_read(ctx, id, expr_arena) {
            // The read's temporary hands its string over to the subject's.
            let outer = ctx.string_receiver.replace(Some(access));
            let mut arena = NodeArena::new();
            let value = lower_class_field_get(ctx, base, access, false, &mut arena);
            ctx.string_receiver.set(outer);
            let value = value?;
            offset = ctx.temps.borrow_mut().hold(subj_frame);
            let mut emitter = Emitter::new(&arena);
            emitter.emit_expr(value, 2);
            out.append(&emitter.into_code());
            out.push(0x31);
            out.extend_from_slice(&offset.to_le_bytes());
        } else if is_kept(ctx, id, expr_arena) {
            // A computed string is moved into the temporary.
            release(ctx, emit_computed_string(ctx, id, expr_arena, out)?);
            offset = ctx.temps.borrow_mut().hold(subj_frame);
            out.push(0x31);
            out.extend_from_slice(&offset.to_le_bytes());
        } else {
            let mut arena = NodeArena::new();
            let root = lower_expr(ctx, id, expr_arena, &mut arena)?;
            offset = ctx.temps.borrow_mut().hold(subj_frame);
            let mut emitter = Emitter::new(&arena);
            let on_fpu = emitter.emit_expr(root, 2) & 1 != 0;
            emitter.emit_store_value(Storage::Frame(offset), lctx, on_fpu);
            out.append(&emitter.into_code());
        }
        Ok(())
    })?;
    Ok(offset)
}

/// The hidden temp a `Select Case` subject is stored in, with the node tag
/// and load/store context of the subject's type.
struct SelectSubject {
    tag: u16,
    conv: u16,
    lctx: usize,
    temp_offset: i16,
}

/// Lower one `Case` arm. Returns the backpatch offset of the jump to the
/// Select end, which is emitted only for a `Case` block that a later arm
/// follows.
fn lower_select_case(
    ctx: &LowerCtx,
    case_id: NodeId,
    subject: &SelectSubject,
    is_last: bool,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<Option<usize>, LowerErrorKind> {
    match expr_arena.get(case_id) {
        ExprNode::CaseBlock { test, body } => {
            // Each `Case` is a statement of its own.
            ctx.temps.borrow_mut().end_statement();
            // `test` is an ArgList of clauses (values / ranges / `Is` tests).
            // A match on ANY clause enters the body: every clause but the last
            // branches TRUE to the body; the last branches FALSE to the next
            // case (so the single-clause form is just compare + BranchFalse).
            let clauses = match expr_arena.get(*test) {
                ExprNode::ArgList { args } => args.clone(),
                _ => return Err(LowerErrorKind::UnsupportedNode),
            };
            if clauses.is_empty() {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            let (body_patches, next_patch) = lower_case_clauses(ctx, &clauses, subject, expr_arena, out)?;
            let body_start = out.len() as u16;
            for p in body_patches {
                patch_u16(out, p, body_start);
            }
            lower_block(ctx, *body, expr_arena, out)?;
            // A matched body jumps to the Select end only when a later case
            // follows it; the last case-arm falls through to the end.
            let end_patch = if is_last { None } else { Some(emit_branch_placeholder(out, 0x1e)) };
            // The final BranchFalse lands at the next case (or the end).
            patch_to_here(out, next_patch);
            Ok(end_patch)
        }
        ExprNode::CaseElse { body } => {
            lower_block(ctx, *body, expr_arena, out)?;
            Ok(None)
        }
        _ => Err(LowerErrorKind::UnsupportedNode),
    }
}

/// Emit each clause's test of a `Case` arm (`clauses` is non-empty). Returns
/// the patches of the branch-true jumps into the body and the patch of the
/// final branch-false jump to the next case.
fn lower_case_clauses(
    ctx: &LowerCtx,
    clauses: &[NodeId],
    subject: &SelectSubject,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(Vec<usize>, usize), LowerErrorKind> {
    let mut body_patches = Vec::new();
    let last = clauses.len() - 1;
    // A clause is on its `Case` line, not on the line of the `Select Case`.
    // What a clause's test makes is released by the test, before its branch.
    let test = |clause| {
        let mut code = Code::new();
        releasing(ctx, &mut code, |code| {
            code.append(&emit_clause_test(
                ctx, clause, subject.tag, subject.conv, subject.lctx, subject.temp_offset,
                expr_arena,
            )?);
            Ok(())
        })
        .map(|()| code)
        .inspect_err(|_| {
            if ctx.error_position.get().is_none() {
                let position = position::first_token(clause, expr_arena, &ctx.module.node_spans);
                ctx.error_position.set(Some(position));
            }
        })
    };
    for &clause in &clauses[..last] {
        out.append(&test(clause)?);
        body_patches.push(emit_branch_placeholder(out, 0x1d));
    }
    out.append(&test(clauses[last])?);
    let next_patch = emit_branch_placeholder(out, 0x1c);
    Ok((body_patches, next_patch))
}

/// An array whose elements can be assigned.
struct StoredArray<'a> {
    /// The variable naming the array.
    resolution: &'a NameResolution,
    element: VbaType,
    /// The declared number of dimensions; a dynamic array declares none.
    dimensions: Option<u16>,
    /// The elements are `String * n`.
    fixed_strings: bool,
}

/// The array `func_id` names when its elements can be assigned: an array the
/// procedure declares, an array parameter, or an array of a standard module. An
/// array of a class module and a `Static` array are not implemented.
fn stored_array<'a>(
    ctx: &'a LowerCtx,
    func_id: NodeId,
) -> Result<StoredArray<'a>, LowerErrorKind> {
    let resolution = ctx
        .module
        .resolutions
        .get(&func_id.0)
        .ok_or(LowerErrorKind::UnsupportedNode)?;
    // An array of a class module is kept in the instance.
    if ctx.class.is_some() && ctx.module_variable(resolution).is_some() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let (_, VbaType::Array(element)) = variable_slot(ctx, resolution)? else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let (dimensions, fixed_length) = match resolution {
        NameResolution::Local { local_idx, .. } => {
            let local = &ctx.proc.locals[*local_idx];
            (local.array_dims, local.fixed_string_len)
        }
        NameResolution::Param { .. } => (None, None),
        other => ctx
            .module_variable(other)
            .map(|(variable, _)| (variable.array_dims, variable.fixed_string_len))
            .ok_or(LowerErrorKind::UnsupportedNode)?,
    };
    Ok(StoredArray {
        resolution,
        element: (**element).clone(),
        dimensions,
        fixed_strings: fixed_length.is_some(),
    })
}

/// Array element store `a(i…) = v`: the value as the element's type, each index
/// as a `Long`, the array, then the store. One index stores through
/// the array directly; more compute the element's address first.
pub(super) fn lower_array_store(
    ctx: &LowerCtx,
    func_id: NodeId,
    args_id: NodeId,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let StoredArray { resolution, element: elem, dimensions: dims, fixed_strings } =
        stored_array(ctx, func_id)?;
    let indices = match expr_arena.get(args_id) {
        ExprNode::ArgList { args } => args.clone(),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    // A dynamic array declares no number of dimensions.
    let count = u16::try_from(indices.len()).map_err(|_| LowerErrorKind::UnsupportedNode)?;
    if count == 0 || dims.is_some_and(|declared| declared != count) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    if fixed_strings {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let elem_tag = vba_type_to_node_tag(&elem).ok_or(LowerErrorKind::UnsupportedType)?;
    let mut on_fpu = false;
    let mut copied = false;
    let mut strings = Vec::new();
    let mut variants = Vec::new();
    let temps_before = ctx.temps_taken();
    match elem {
        VbaType::String => {
            let releases = lower_string_element_value(ctx, value_id, expr_arena, out)?;
            (strings, variants) = (releases.strings, releases.variants);
            copied = true;
        }
        VbaType::Variant => {
            let mut arena = NodeArena::new();
            let value = lower_string_or_variant_value(ctx, value_id, expr_arena, &mut arena)?
                .ok_or(LowerErrorKind::UnsupportedNode)?;
            let mut emitter = Emitter::new(&arena);
            emitter.emit_expr(value.node, 2);
            out.append(&emitter.into_code());
            strings = value.strings;
            match value.transfer {
                Transfer::Copy => copied = true,
                Transfer::Move(releases) => variants = releases,
            }
        }
        _ => {
            // The element is assigned from an operand.
            let (value, fpu) = lower_converted(ctx, value_id, expr_arena, Some(elem_tag), 2)?;
            out.append(&value);
            on_fpu = fpu;
        }
    }
    let temps_of_value = ctx.temps_taken();
    for &idx in &indices {
        out.append(&lower_expr_to_bytes_coerced(ctx, idx, expr_arena, Some(8))?);
    }
    // Where temporaries are needed both by the value and by an index, their
    // order in the frame is not implemented.
    if temps_of_value > temps_before && ctx.temps_taken() > temps_of_value {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    super::element::emit_array(ctx, resolution, out)?;
    emit_element_store(&elem, count, on_fpu, copied, out)?;
    emit_temp_release_list(&strings, out);
    if !variants.is_empty() {
        emit_variant_temp_free(out, &variants);
    }
    Ok(())
}

/// The store into an array element, once the value, the indices and the
/// array's address are pushed. One index stores through the array directly;
/// with more, the element's address is computed from their number and the
/// value stored through it.
fn emit_element_store(
    elem: &VbaType,
    count: u16,
    on_fpu: bool,
    copied: bool,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    // The element type's place in a run of store instructions.
    let class = match elem {
        VbaType::Byte => Some(0),
        VbaType::Integer | VbaType::Boolean => Some(1),
        VbaType::Long => Some(2),
        VbaType::Single => Some(3),
        VbaType::Double | VbaType::Date => Some(4),
        VbaType::Currency => Some(5),
        VbaType::Variant => Some(6),
        VbaType::String => Some(7),
        _ => None,
    };
    let class = class.ok_or(LowerErrorKind::UnsupportedType)?;
    // A value on the floating-point stack, and a `String` or `Variant` that is
    // copied rather than moved, have their own instructions.
    let variation = if on_fpu {
        6
    } else if copied {
        10
    } else {
        0
    };
    let arena = NodeArena::new();
    let mut emitter = Emitter::new(&arena);
    if count == 1 {
        emitter.emit_opcode((0x1a0 | class) + variation);
    } else {
        emitter.emit_opcode_with_operand(0x18d, count);
        emitter.emit_opcode_with_operand((0x280 | class) + variation, 0);
    }
    out.append(&emitter.into_code());
    Ok(())
}
