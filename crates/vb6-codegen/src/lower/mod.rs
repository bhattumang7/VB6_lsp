//! AST-to-P-code lowering: walks a `BoundModule`/`BoundProc` from vb6-sema and
//! emits the runtime P-code byte stream via the reference emitter.
//!
//! The entry point is [`lower_proc`].  It builds local/param/global frame
//! layouts (matching VB6's exact slot ordering), walks the body
//! [`ExprNode::Block`] recursively, and for each statement that can be lowered
//! builds a [`NodeArena`] sub-tree and calls [`Emitter::emit_expr`] followed
//! by the appropriate typed store.
//!
//! Unhandled constructs return [`LowerError::UnsupportedNode`] or
//! [`LowerError::UnsupportedType`] — never a silently wrong byte.

use std::cell::{Cell, RefCell};
use std::collections::HashMap;

use vb6_sema::sema::{
    BoundModule, BoundProc, BoundVar, BuiltinCall, ExternalClass, RtcArg, UnaryIntrinsic, VbaType,
    NameResolution, CompareMode,
};
use vb6_syntax::frontend::ast::{ExprArena, ExprNode, AstLit, BinOpKind, UnOpKind, DoKind, ExitKind, FileIoKind, LabelRef, OnErrorKind, ResumeTarget};
use vb6_syntax::support::arena::NodeId;

use crate::bind::{LocalVar, ParamVar, ProcFrame, UdtLocal};
use crate::constants::{Code, Constant, ConstantTable, ConstantUse};
use crate::bridge::{load_store_ctx, param_frame_from_types, type_ctx, UnsupportedType};
use crate::emit::Emitter;
use crate::module_data::DataBlock;
use crate::node::{NodeArena, NodeRef};

mod assign;
mod data;
mod decl;
mod expr;
mod file_io;
mod frame;
mod intrinsics;
mod objects;
mod project;
mod result;
mod set;
mod stmt;

use decl::*;
use stmt::*;
use result::{exit_code, ResultKind};
pub use data::{ModuleData, ModuleVariable, StaticData, StaticVariable};
use project::{names_procedure, Home};
pub use frame::{FrameInfo, FrameVariable, LineLabel, ProcedureFrame};

/// Errors that can arise while lowering a proc.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum LowerError {
    /// A variable or literal has a type whose P-code emission is not
    /// implemented (e.g. a user-defined type in an unsupported position).
    UnsupportedType,
    /// A name reference has no entry in `BoundModule.resolutions`.
    Unresolved,
    /// An AST node kind the lowering pass cannot yet handle.
    UnsupportedNode,
    /// `proc_idx` exceeds `module.procs.len()`.
    ProcIndexOutOfRange,
    /// The procedure does not fit the 16-bit offsets of its descriptor.
    ProcedureTooLarge,
    /// Module or static data, a record or an in-place array passes the
    /// 64 KB limit.
    DataTooLarge,
    /// A numeric line label outside the range of line numbers.
    LineNumberOutOfRange,
}

impl From<UnsupportedType> for LowerError {
    fn from(_: UnsupportedType) -> Self {
        LowerError::UnsupportedType
    }
}

/// Map a `VbaType` to the VB6 internal type tag stored in the high 16 bits of
/// an expression node's `word[0]`.
///
/// Node type tags (the high 16 bits of word[0]): Integer=6, Long=8, Single=0xa,
/// Double=0xb, Date=0xc, Currency=0xd, Variant=0xf, String=0x10, Object=0x16.
/// A Boolean *value* is operated on as Integer (tag 6) - VB6 selects opcodes by
/// the Integer class for Boolean - so it shares tag 6 here (its declaration kind
/// 3 is a separate namespace).
fn vba_type_to_node_tag(ty: &VbaType) -> Option<u16> {
    match ty {
        VbaType::Integer | VbaType::Boolean => Some(6),
        VbaType::Long => Some(8),
        VbaType::Single => Some(10),
        VbaType::Double => Some(11),
        VbaType::Currency => Some(0xd),
        VbaType::Date => Some(0xc),
        VbaType::Byte => Some(5),
        VbaType::String => Some(0x10),
        VbaType::Variant => Some(0xf),
        VbaType::Object => Some(0x16),
        _ => None,
    }
}

/// Map a `BinOpKind` to its bound-node opcode.
/// Returns `None` for operators whose P-code bytes are not implemented.
fn binop_node_opcode(op: BinOpKind) -> Option<u16> {
    Some(match op {
        BinOpKind::Add => 0x16,
        BinOpKind::Sub => 0x17,
        BinOpKind::Mul => 0x18,
        // Div (`/`) takes the place between `*` and `^` and is emitted like
        // the other arithmetic operators.
        BinOpKind::Div => 0x19,
        // The multiplicative and logical operators, ranked by precedence:
        //   `\`  (integer divide) -> 0x1e   Mod -> 0x1d
        //   Eqv -> 0x20                      Imp -> 0x1f
        // (precedence ladder * / > \ > Mod > + - and And > Or > Xor > Eqv > Imp).
        BinOpKind::IDiv => 0x1e,
        BinOpKind::Mod => 0x1d,
        BinOpKind::Or  => 0x21,
        BinOpKind::Xor => 0x22,
        BinOpKind::And => 0x23,
        BinOpKind::Eqv => 0x20,
        BinOpKind::Imp => 0x1f,
        // String concatenation (`&`): node 0x24; the String-tagged emitter case
        // emits the concat opcode (0x2a). Result is a fresh string temp.
        BinOpKind::Cat => 0x24,
        // String `Like` pattern match: bound opcode 0x25 (a comparison);
        // for a String LHS, base 0x77 + offset 7 -> 0x7e -> fb 7e.
        BinOpKind::Like => 0x25,
        BinOpKind::Eq  => 0x26,
        BinOpKind::Ne  => 0x27,
        BinOpKind::Le  => 0x28,
        BinOpKind::Ge  => 0x29,
        BinOpKind::Lt  => 0x2a,
        BinOpKind::Gt  => 0x2b,
        _ => return None,
    })
}

fn is_comparison_op(op: BinOpKind) -> bool {
    matches!(
        op,
        BinOpKind::Eq | BinOpKind::Ne | BinOpKind::Lt | BinOpKind::Le | BinOpKind::Gt | BinOpKind::Ge
            | BinOpKind::Like
    )
}

/// Count the number of For loops directly or indirectly in an AST subtree.
/// Each For loop needs 2 hidden Long slots in the frame.
fn count_for_loops(node_id: NodeId, expr_arena: &ExprArena) -> usize {
    let node = expr_arena.get(node_id);
    let own = usize::from(matches!(node, ExprNode::For { .. }));
    own + nested_stmts(node)
        .unwrap_or_default()
        .into_iter()
        .map(|id| count_for_loops(id, expr_arena))
        .sum::<usize>()
}

/// Collect, in statement order, the subject expression of every `Select Case` in
/// a subtree. Each needs one hidden frame slot (typed as the subject) to hold the
/// evaluated subject across the per-case comparisons.
fn collect_select_subjects(node_id: NodeId, expr_arena: &ExprArena, out: &mut Vec<NodeId>) {
    let node = expr_arena.get(node_id);
    if let ExprNode::SelectCase { subject, .. } = node {
        out.push(*subject);
    }
    for id in nested_stmts(node).unwrap_or_default() {
        collect_select_subjects(id, expr_arena, out);
    }
}

/// Lower a single `BoundProc` to its P-code byte vector.
///
/// Frame layout follows VB6's exact convention: locals at negative offsets
/// from -136 downward (4 bytes per Integer/Long/Single/Object, 8 bytes per
/// Double/Currency), params at positive offsets from +12 upward.
///
/// For loops each need 2 hidden Long slots allocated below all user locals.
/// These are pre-allocated here by scanning the body first.
///
/// `module_desc` is the compiled module-object descriptor word — `0x0008` for
/// the primary module in a single-module project.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ModuleCode {
    /// The constant table, in operand order.
    pub constants: Vec<Constant>,
    /// One entry per procedure, in declaration order. A `Declare` has no code.
    pub procs: Vec<ProcCode>,
    /// The frame of each procedure, parallel to `procs`.
    pub frames: Vec<ProcedureFrame>,
    /// Where the module-level variables live.
    pub data: ModuleData,
    /// Where the `Static` locals of all procedures live.
    pub statics: StaticData,
}

/// The p-code of one procedure.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ProcCode {
    pub code: Vec<u8>,
    /// The constant operands of the code, in emission order.
    pub constants: Vec<ConstantUse>,
}

/// Lower every procedure of a module in declaration order, numbering the
/// operands of all of them in one constant table.
pub fn lower_module(
    module: &BoundModule,
    expr_arena: &ExprArena,
    module_desc: u16,
) -> Result<ModuleCode, LowerError> {
    let empty = HashMap::new();
    lower_module_with_classes(module, expr_arena, module_desc, &empty)
}

/// Like [`lower_module`] for module `index` of a project, bound with
/// `bind_in_project`, so that calls and variables of the other modules can be
/// lowered. `standard_modules` has an entry for every module, at the index the
/// binding knows it by: the bound module for a standard module (the one being
/// lowered included), `None` for any other kind.
pub fn lower_module_in_project(
    standard_modules: &[Option<&BoundModule>],
    index: usize,
    expr_arena: &ExprArena,
    module_desc: u16,
) -> Result<ModuleCode, LowerError> {
    let module = standard_modules
        .get(index)
        .copied()
        .flatten()
        .ok_or(LowerError::ProcIndexOutOfRange)?;
    let place = Place { project: standard_modules, module_index: Some(index), module_desc };
    lower_all(module, expr_arena, place)
}

/// The project around the module being lowered.
#[derive(Clone, Copy)]
struct Place<'m> {
    project: &'m [Option<&'m BoundModule>],
    module_index: Option<usize>,
    module_desc: u16,
}

impl Place<'_> {
    fn alone(module_desc: u16) -> Self {
        Place { project: &[], module_index: None, module_desc }
    }
}

/// Like [`lower_module`], but with the known-external-classes table (`Dim o As
/// New ClassName` / `o.Field`) needed to lower a class instance's frame slot
/// and member access — see [`bind_with_classes`](vb6_sema::sema::bind_with_classes)
/// (the sema-side counterpart that types `o.Field`; this is codegen's, keyed
/// the same way, needed for the field's vtable dispatch slot / frame layout).
pub fn lower_module_with_classes(
    module: &BoundModule,
    expr_arena: &ExprArena,
    module_desc: u16,
    _known_classes: &HashMap<String, ExternalClass>,
) -> Result<ModuleCode, LowerError> {
    lower_all(module, expr_arena, Place::alone(module_desc))
}

fn lower_all(
    module: &BoundModule,
    expr_arena: &ExprArena,
    place: Place,
) -> Result<ModuleCode, LowerError> {
    let mut table = ConstantTable::default();
    let data = data::module_data(module)?;
    let mut static_block = DataBlock::default();
    let mut statics = Vec::new();
    let mut procs = Vec::with_capacity(module.procs.len());
    let mut frames = Vec::with_capacity(module.procs.len());
    for idx in 0..module.procs.len() {
        // A `Declare` (external DLL function) is collected as a callable
        // procedure with no body (`body == u32::MAX`). Keeping an entry for it
        // keeps every other procedure's index.
        if module.procs[idx].body == u32::MAX {
            procs.push(ProcCode::default());
            frames.push(ProcedureFrame::External);
            continue;
        }
        let body = lower_body(module, idx, expr_arena, place, static_block)?;
        static_block = body.static_block;
        statics.extend(body.statics);
        frames.push(body.frame);
        let (code, constants) = table.number(body.code);
        procs.push(ProcCode { code, constants });
    }
    let statics = StaticData { variables: statics, size: static_block.size() };
    Ok(ModuleCode { constants: table.into_entries(), procs, frames, data, statics })
}

/// Lower one procedure as if it were the only one of its module: its constant
/// operands are numbered from zero.
pub fn lower_proc(
    module: &BoundModule,
    proc_idx: usize,
    expr_arena: &ExprArena,
    module_desc: u16,
) -> Result<Vec<u8>, LowerError> {
    let empty = HashMap::new();
    lower_proc_with_classes(module, proc_idx, expr_arena, module_desc, &empty)
}

/// Like [`lower_proc`], but with the known-external-classes table — see
/// [`lower_module_with_classes`].
pub fn lower_proc_with_classes(
    module: &BoundModule,
    proc_idx: usize,
    expr_arena: &ExprArena,
    module_desc: u16,
    _known_classes: &HashMap<String, ExternalClass>,
) -> Result<Vec<u8>, LowerError> {
    let body =
        lower_body(module, proc_idx, expr_arena, Place::alone(module_desc), DataBlock::default())?;
    Ok(ConstantTable::default().number(body.code).0)
}

struct LoweredBody {
    code: Code,
    /// The static block after the procedure's `Static` locals.
    static_block: DataBlock,
    statics: Vec<StaticVariable>,
    frame: ProcedureFrame,
}

/// Lower one procedure's body.
///
/// Frame layout: locals at negative offsets from -136 downward (4 bytes per
/// Integer/Long/Single/Object, 8 bytes per Double/Currency), parameters at
/// positive offsets from +12 upward. Each `For` loop needs two hidden Long
/// slots below the user locals, found by scanning the body first.
///
/// `place.module_desc` is the compiled module-object descriptor word — `0x0008`
/// for the primary module in a single-module project.
fn lower_body<'m>(
    module: &'m BoundModule,
    proc_idx: usize,
    expr_arena: &ExprArena,
    place: Place<'m>,
    static_block: DataBlock,
) -> Result<LoweredBody, LowerError> {
    let proc = module.procs.get(proc_idx).ok_or(LowerError::ProcIndexOutOfRange)?;

    let user_local_count = proc.locals.len();

    // Build the local frame directly so `Const` locals can be skipped: a const
    // occupies NO frame space (VB6 folds it to a literal at each use site), but
    // keeps an index-aligned placeholder slot so `NameResolution::Local`'s
    // `local_idx` still maps directly. For-loop hidden slots and Select-subject
    // temps are declared on the same frame, after the user locals.
    let mut frame = ProcFrame::new();
    let LocalLayout { slots: mut local_slots, udts, classes, static_offsets, statics, static_block } =
        layout_user_locals(module, proc_idx, &mut frame, static_block)?;
    let mut locals = frame::frame_variables(proc, &local_slots, &udts);
    let result_kind = result::ResultKind::of(module, proc)?;
    let result = frame::take_result(&mut locals, result_kind.is_some());
    let locals_low = frame.low();

    // 2 Long hidden slots per For loop.
    let for_count = count_for_loops(NodeId(proc.body), expr_arena);
    push_hidden_slots(&mut local_slots, &mut frame, 2, for_count * 2);

    // One hidden slot per Select Case, typed as its subject.
    let select_base = local_slots.len();
    let mut select_subjects = Vec::new();
    collect_select_subjects(NodeId(proc.body), expr_arena, &mut select_subjects);
    for &subj in &select_subjects {
        let ty = module.types.get(&subj.0).cloned().unwrap_or(VbaType::Long);
        let tctx = type_ctx(&ty).ok_or(LowerError::UnsupportedType)?;
        local_slots.push(frame.declare_anon(tctx));
    }

    // One hidden 16-byte Variant temp per Variant-target assignment.
    let variant_base = local_slots.len();
    let variant_temps = count_variant_assigns(module, NodeId(proc.body), expr_arena);
    push_hidden_slots(&mut local_slots, &mut frame, 10, variant_temps);

    // One hidden 4-byte string temp per intermediate result in a concat chain.
    let concat_base = local_slots.len();
    let concat_temps = count_concat_temps(module, proc, NodeId(proc.body), expr_arena);
    push_hidden_slots(&mut local_slots, &mut frame, 5, concat_temps);

    // One hidden 16-byte string-result temp per String-returning runtime intrinsic
    // call (Chr/Space), used to receive the runtime function's result.
    let string_rtc_base = local_slots.len();
    let string_rtc_temps = count_string_rtc_temps(module, NodeId(proc.body), expr_arena);
    push_hidden_slots(&mut local_slots, &mut frame, 10, string_rtc_temps);

    // One hidden 4-byte BSTR temp per runtime-string call argument (the owned result
    // copied for a ByVal String parameter), placed after the 16-byte string temps.
    let owned_copy_base = local_slots.len();
    let owned_copy_temps = count_owned_copy_temps(module, NodeId(proc.body), expr_arena);
    push_hidden_slots(&mut local_slots, &mut frame, 5, owned_copy_temps);

    // Hidden scratch temps for the proc's class-member vtable dispatch use:
    // a Get access (`x = o.F`/`x = o.P`) writes its out-parameter through
    // one, a Property-Let call (`o.P = v`) stages its argument through one
    // (`0x59 <offset>`) before the vtable call, a Property-Set call stages
    // its argument through one (`fd 9c <offset>`), and a class-method call
    // stages each of its own arguments (plus a Function's result, in value
    // position) through one apiece — a plain-field store needs no staging.
    // One region per distinct frame type context (`ClassMemberRegion`): different
    // contexts never share an area, repeated accesses of one context reuse its
    // slots - see `decl::class_member_regions`.
    let mut class_member_bases: std::collections::HashMap<usize, usize> = std::collections::HashMap::new();
    for region in class_member_regions(module, NodeId(proc.body), expr_arena)? {
        class_member_bases.insert(region.type_ctx, local_slots.len());
        push_hidden_slots(&mut local_slots, &mut frame, region.type_ctx, region.slots);
    }

    // `ParamArray` is the variadic inter-procedure-call argument mechanism (the
    // callee receives a packed array of the caller's trailing arguments); it
    // belongs to the procedure-call tier, which is out of scope. Gate it cleanly
    // rather than emit a wrong frame.
    if proc.params.iter().any(|p| p.flags.param_array) {
        return Err(LowerError::UnsupportedNode);
    }
    // A class reference takes the place of an `Object`.
    let param_types: Vec<VbaType> = proc
        .params
        .iter()
        .map(|p| match &p.vba_type {
            VbaType::UserDefined(sym) if module.class_field_info.contains_key(sym) => {
                VbaType::Object
            }
            other => other.clone(),
        })
        .collect();
    let param_byref: Vec<bool> = proc.params.iter().map(|p| !p.flags.by_val).collect();

    let (mut param_slots, mut parameters_end) =
        param_frame_from_types(&param_types, &param_byref)?;
    if result_kind.is_some_and(result::ResultKind::by_reference) {
        param_slots.iter_mut().for_each(|slot| slot.frame_offset += 4);
        parameters_end += 4;
    }
    let mut global_offsets = vec![None; module.module_vars.len()];
    for variable in data::module_data(module)?.variables {
        global_offsets[variable.var_idx] = Some(variable.offset);
    }

    let frame_low = frame.low();
    let unlisted_temporaries = frame_low != locals_low;

    let ctx = LowerCtx {
        module,
        proc,
        local_slots,
        local_udts: udts,
        local_classes: classes,
        param_slots,
        global_offsets,
        user_local_count,
        for_next_pair: Cell::new(0),
        select_base,
        select_next: Cell::new(0),
        variant_base,
        variant_next: Cell::new(0),
        concat_base,
        concat_next: Cell::new(0),
        string_rtc_base,
        string_rtc_next: Cell::new(0),
        owned_copy_base,
        owned_copy_next: Cell::new(0),
        class_member_bases,
        redimmed_arrays: RefCell::new(std::collections::HashSet::new()),
        labels: RefCell::new(Vec::new()),
        goto_patches: RefCell::new(Vec::new()),
        numeric_labels: RefCell::new(Vec::new()),
        wide_operands: RefCell::new(Vec::new()),
        exit_stack: RefCell::new(Vec::new()),
        module_desc: place.module_desc,
        project: place.project,
        module_index: place.module_index,
        static_offsets,
        line_tracking: proc_needs_line_tracking(NodeId(proc.body), expr_arena),
        line_markers: RefCell::new(Vec::new()),
        member_symbol: RefCell::new(None),
    };

    let mut out = Code::new();
    // When the procedure needs line tracking, the table opens with a header marker
    // (0x00 + delta to the first statement marker).
    if ctx.line_tracking {
        ctx.line_markers.borrow_mut().push(out.len());
        out.extend_from_slice(&[0x00, 0x00]);
    }
    lower_block(&ctx, NodeId(proc.body), expr_arena, &mut out)?;
    // …and closes with a trailer marker (delta 0), then the whole marker set is
    // backpatched into a forward-delta chain.
    if ctx.line_tracking {
        ctx.line_markers.borrow_mut().push(out.len());
        out.extend_from_slice(&[0x00, 0x00]);
        patch_line_markers(&ctx, &mut out)?;
    }

    patch_goto_jumps(&ctx, &mut out)?;
    // Every procedure's p-code ends with the instruction that leaves it,
    // whatever the last statement is: after an explicit `Exit Sub` there are
    // two (`Sub Main() : Exit Sub : End Sub` is `14 14`).
    out.extend_from_slice(result::exit_code(result_kind));

    let frame = frame::procedure_frame(
        &ctx,
        FrameInfo {
            result,
            parameters_end,
            frame_low,
            locals,
            unlisted_temporaries,
            line_labels: Vec::new(),
            wide_operands: Vec::new(),
        },
    )?;
    Ok(LoweredBody { code: out, static_block, statics, frame })
}

/// A statement marker whose 1-byte operand is the distance to the next one.
const LINE_MARKER: u8 = 0x00;
/// A statement marker whose operand indexes the procedure's wide values, for
/// a distance that does not fit in a byte.
const WIDE_LINE_MARKER: u8 = 0x02;

/// Backpatch the line-table markers into a forward-delta chain: each marker
/// gives the byte distance to the next one.
fn patch_line_markers(ctx: &LowerCtx, out: &mut Code) -> Result<(), LowerError> {
    let markers = ctx.line_markers.borrow();
    for w in markers.windows(2) {
        debug_assert_eq!(out[w[0]], LINE_MARKER);
        let delta = w[1] - w[0];
        out[w[0] + 1] = match u8::try_from(delta) {
            Ok(delta) => delta,
            Err(_) => {
                // A distance beyond 16 bits means a procedure too large to
                // be described at all.
                let delta = u16::try_from(delta).map_err(|_| LowerError::ProcedureTooLarge)?;
                let mut wide = ctx.wide_operands.borrow_mut();
                let index = wide.len();
                wide.push(delta);
                out[w[0]] = WIDE_LINE_MARKER;
                // The operand keeps the low byte of the index.
                index as u8
            }
        };
    }
    Ok(())
}

/// Resolve forward/backward `GoTo` jumps now that every label's byte offset
/// is known.
fn patch_goto_jumps(ctx: &LowerCtx, out: &mut Code) -> Result<(), LowerError> {
    let labels = ctx.labels.borrow();
    for (target, patch) in ctx.goto_patches.borrow().iter() {
        let off = labels
            .iter()
            .find(|(l, _)| l == target)
            .map(|(_, o)| *o)
            .ok_or(LowerError::Unresolved)?;
        out[*patch..*patch + 2].copy_from_slice(&off.to_le_bytes());
    }
    Ok(())
}

/// Declare `count` anonymous frame slots of the given type context.
fn push_hidden_slots(slots: &mut Vec<LocalVar>, frame: &mut ProcFrame, type_ctx: usize, count: usize) {
    for _ in 0..count {
        slots.push(frame.declare_anon(type_ctx));
    }
}

/// The user-declared locals' frame bindings, all parallel to the procedure's
/// declared locals.
struct LocalLayout {
    slots: Vec<LocalVar>,
    udts: Vec<Option<UdtLocal>>,
    classes: Vec<Option<ExternalClass>>,
    /// Byte offset of each local within the static block (meaningful only for
    /// static locals).
    static_offsets: Vec<u16>,
    statics: Vec<StaticVariable>,
    /// The static block after the last static local.
    static_block: DataBlock,
}

/// One local's binding: its frame slot plus the optional UDT / class binding.
type LocalBinding = (LocalVar, Option<UdtLocal>, Option<ExternalClass>);

/// An index-aligned slot for a local that owns no frame storage of its own.
const PLACEHOLDER_SLOT: LocalVar = LocalVar { type_ctx: 0, frame_offset: 0 };

/// Lay out every user-declared local. Static locals live in the module's static
/// block, not in the frame.
fn layout_user_locals(
    module: &BoundModule,
    proc_idx: usize,
    frame: &mut ProcFrame,
    static_block: DataBlock,
) -> Result<LocalLayout, LowerError> {
    let proc = &module.procs[proc_idx];
    let n = proc.locals.len();
    let mut layout = LocalLayout {
        slots: Vec::with_capacity(n),
        udts: Vec::with_capacity(n),
        classes: Vec::with_capacity(n),
        static_offsets: Vec::with_capacity(n),
        statics: Vec::new(),
        static_block,
    };
    for (local_idx, v) in proc.locals.iter().enumerate() {
        let (slot, udt, class) = if v.is_static {
            // Access to static records, class references, arrays and
            // fixed-length strings is not lowered.
            if matches!(v.vba_type, VbaType::UserDefined(_) | VbaType::Array(_))
                || v.fixed_string_len.is_some()
            {
                return Err(LowerError::UnsupportedType);
            }
            let kind = data::variable_kind(module, v)?;
            let offset = layout.static_block.place(&kind)?;
            layout.static_offsets.push(offset);
            layout.statics.push(StaticVariable {
                proc_idx,
                local_idx,
                sym_id: v.sym_id,
                offset,
                kind,
            });
            // No frame slot: a placeholder keeps local_idx aligned.
            (PLACEHOLDER_SLOT, None, None)
        } else {
            layout.static_offsets.push(0);
            layout_frame_local(module, v, frame)?
        };
        layout.slots.push(slot);
        layout.udts.push(udt);
        layout.classes.push(class);
    }
    Ok(layout)
}

/// Bind one non-static local to its frame storage.
fn layout_frame_local(
    module: &BoundModule,
    v: &BoundVar,
    frame: &mut ProcFrame,
) -> Result<LocalBinding, LowerError> {
    if v.is_const {
        return Ok((PLACEHOLDER_SLOT, None, None));
    }
    if let Some(n) = v.fixed_string_len {
        // A fixed-length string (`As String * n`) holds an inline Unicode
        // buffer of `n` chars = 2*n bytes.
        let size = 2 * (n as i16);
        return Ok((frame.declare_anon_bytes(size), None, None));
    }
    if matches!(v.vba_type, VbaType::Array(_)) {
        return Ok((layout_array_local(v, frame), None, None));
    }
    if let VbaType::UserDefined(type_sym) = &v.vba_type {
        return layout_user_defined_local(module, *type_sym, frame);
    }
    let tctx = type_ctx(&v.vba_type).ok_or(LowerError::UnsupportedType)?;
    Ok((frame.declare_anon(tctx), None, None))
}

fn layout_array_local(v: &BoundVar, frame: &mut ProcFrame) -> LocalVar {
    match v.array_dims {
        // A fixed array is a SAFEARRAY descriptor (size-independent of the
        // element count — data is heap-allocated): 20 bytes + 8 per
        // dimension (28 for 1-D, 36 for 2-D); the LdAddr target sits 4
        // bytes above the slot bottom.
        Some(dims) => {
            let mut slot = frame.declare_anon_bytes(20 + 8 * dims as i16);
            slot.frame_offset += 4;
            slot
        }
        // A dynamic array (`Dim a()`) is a 4-byte pointer slot; the array
        // is allocated by `ReDim`.
        None => frame.declare_anon_bytes(4),
    }
}

/// Bind a local of a user-defined type: either a class instance or a
/// `Type...End Type` record.
fn layout_user_defined_local(
    module: &BoundModule,
    type_sym: u32,
    frame: &mut ProcFrame,
) -> Result<LocalBinding, LowerError> {
    if let Some(class) = module.class_field_info.get(&type_sym) {
        // A class-instance local (`Dim o As New ClassName`): a plain
        // 4-byte object reference (ctx 0 — the same "Object/untyped
        // pointer" frame class already mapped in bridge.rs::type_ctx),
        // NOT an embedded struct like a UDT — the field's storage lives
        // in the (separately allocated) object instance, reached via the
        // vtable-dispatch mechanism (emit/reference.rs's class-member
        // path), not a frame offset. The slot list keeps an
        // index-aligned slot; the real binding lives in the class list.
        return Ok((frame.declare_anon(0), None, Some(class.clone())));
    }
    // A `Type...End Type`-typed local: lay out one frame slot sized for
    // every declared field (uniform-size fields only — see
    // `ProcFrame::declare_udt_local`). The slot list keeps an
    // index-aligned placeholder; the real binding lives in the UDT list.
    let decl = module
        .type_decls
        .iter()
        .find(|d| d.sym_id == type_sym)
        .ok_or(LowerError::Unresolved)?;
    let field_ctxs: Vec<usize> = decl
        .members
        .iter()
        .map(|m| type_ctx(&m.vba_type).ok_or(LowerError::UnsupportedType))
        .collect::<Result<_, _>>()?;
    let udt = frame.declare_anon_udt(&field_ctxs);
    Ok((PLACEHOLDER_SLOT, Some(udt), None))
}

// ── Internal lowering context ─────────────────────────────────────────────────

struct LowerCtx<'m> {
    module: &'m BoundModule,
    /// The project's standard modules by index; empty for a module lowered
    /// alone.
    project: &'m [Option<&'m BoundModule>],
    module_index: Option<usize>,
    proc: &'m BoundProc,
    local_slots: Vec<LocalVar>,
    /// A `Type...End Type`-typed local's UDT binding, parallel to
    /// `local_slots` (`None` for every non-UDT local).
    local_udts: Vec<Option<UdtLocal>>,
    /// A class-instance local's field list, parallel to `local_slots` (`None`
    /// for every non-class local).
    local_classes: Vec<Option<ExternalClass>>,
    param_slots: Vec<ParamVar>,
    /// Data offset of each module variable; `None` for a `Const`.
    global_offsets: Vec<Option<u16>>,
    /// Number of user-declared locals (hidden For-loop slots come after).
    user_local_count: usize,
    /// Which hidden-slot pair the next For loop should use.
    for_next_pair: Cell<usize>,
    /// Frame index of the first Select-subject temp slot.
    select_base: usize,
    /// Which Select-subject temp slot the next Select Case should use.
    select_next: Cell<usize>,
    /// Frame index of the first Variant-assignment temp slot.
    variant_base: usize,
    /// Which Variant temp slot the next Variant assignment should use.
    variant_next: Cell<usize>,
    /// Frame index of the first concat-chain string temp slot.
    concat_base: usize,
    /// Which concat temp slot the next concat-chain intermediate should use.
    concat_next: Cell<usize>,
    /// Frame index of the first String-returning-runtime-intrinsic result temp.
    string_rtc_base: usize,
    /// Which string-result temp slot the next such intrinsic should use.
    string_rtc_next: Cell<usize>,
    /// Frame index of the first 4-byte owned-string call-argument copy temp.
    owned_copy_base: usize,
    /// Which owned-copy temp slot the next runtime-string call argument should use.
    owned_copy_next: Cell<usize>,
    /// Frame index of each class-member vtable-dispatch scratch REGION's
    /// first slot, keyed by frame type-context (`crate::bridge::type_ctx`'s
    /// index space) — see `decl::ClassMemberRegion` and the allocation
    /// comment in `lower_proc`. One entry per distinct context the proc
    /// actually needs; absent entirely when the proc has no class-member
    /// access at all.
    class_member_bases: std::collections::HashMap<usize, usize>,
    /// Array-local indices that have already had a `ReDim` (Preserve or not)
    /// lowered earlier in this procedure (textual/tree-walk order). A
    /// `ReDim Preserve` reaching the same local again pushes an explicit
    /// lower-bound-0 literal for a bare upper bound; a first `ReDim Preserve`
    /// omits the push. The behaviour across branches and loops follows textual
    /// order.
    redimmed_arrays: RefCell<std::collections::HashSet<usize>>,
    /// Label definitions: `(label, byte offset)`, filled as labels are emitted.
    labels: RefCell<Vec<(LabelRef, u16)>>,
    /// Pending `GoTo` jumps: `(target label, patch offset)`, patched at proc end.
    goto_patches: RefCell<Vec<(LabelRef, usize)>>,
    /// Numeric labels in the order the code first mentions them.
    numeric_labels: RefCell<Vec<LabelRef>>,
    /// Values of operands too wide for their instruction, by index.
    wide_operands: RefCell<Vec<u16>>,
    /// Stack of `Exit For`/`Exit Do` patch lists — one per active loop; each entry
    /// is a byte offset to backpatch with the loop-end offset.
    exit_stack: RefCell<Vec<Vec<usize>>>,
    /// Compiled module-object descriptor word (used to address module globals and
    /// per-procedure static storage).
    module_desc: u16,
    /// Byte offset of each local within the procedure's static block; meaningful
    /// only for entries whose `BoundVar.is_static` is set.
    static_offsets: Vec<u16>,
    /// True when the procedure needs the statement line-number table (it has a
    /// numeric line label, a `Resume`, or `On Error Resume Next`). When set, a
    /// `0x00 <delta>` marker is threaded before each code-emitting statement.
    line_tracking: bool,
    /// Byte offsets of every emitted line-table marker (header, per-statement, and
    /// trailer), in emission (byte) order — backpatched into a forward-delta chain.
    line_markers: RefCell<Vec<usize>>,
    /// Scratch side-channel: the `SymbolContext` a just-lowered UDT field
    /// reference (`lower_udt_field_access`) needs its `Emitter` to carry.
    /// Building the node and resolving its context happen in the same pass,
    /// but the `Emitter` is constructed by the statement-level caller after
    /// the whole tree is built — the caller takes this (via
    /// `member_symbol.borrow_mut().take()`) and attaches it before emitting,
    /// same pattern as this context's other `Cell`/`RefCell` scratch state.
    member_symbol: RefCell<Option<crate::emit::SymbolContext>>,
}

impl<'m> LowerCtx<'m> {
    /// Whether the module's `Option Compare` has strings and Variants compared
    /// as text.
    fn compares_text(&self) -> bool {
        self.module.option_compare != CompareMode::Binary
    }

    /// Allocate a comparison of `lhs` with `rhs`, the operands being of the
    /// same type.
    fn alloc_comparison(
        &self,
        arena: &mut NodeArena,
        opcode: u16,
        type_tag: u16,
        lhs: NodeRef,
        rhs: NodeRef,
    ) -> NodeRef {
        let node = NodeArena::node(opcode, type_tag, lhs.0, rhs.0, 0, 0);
        let operands = arena.get(lhs).type_tag();
        let text = self.compares_text() && matches!(operands, 0xf | 0x10);
        arena.alloc(if text { NodeArena::text_comparison(node) } else { node })
    }

    fn local_type(&self, idx: usize) -> &VbaType {
        &self.proc.locals[idx].vba_type
    }
    fn local_udt(&self, idx: usize) -> Option<UdtLocal> {
        self.local_udts[idx].clone()
    }
    fn local_class(&self, idx: usize) -> Option<&ExternalClass> {
        self.local_classes[idx].as_ref()
    }
    fn param_type(&self, idx: usize) -> &VbaType {
        &self.proc.params[idx].vba_type
    }
    /// The data offset of a module variable.
    fn global_offset(&self, idx: usize) -> Result<u16, LowerError> {
        self.global_offsets[idx].ok_or(LowerError::Unresolved)
    }

    /// The frame offset of a class-member scratch region's FIRST slot for
    /// the given frame type-context — see `class_member_bases`. Every call
    /// site that reaches this has already had its own need for this exact
    /// context counted by `decl::class_member_regions` during frame
    /// construction, so the region is always present; a missing entry is an
    /// internal inconsistency between the counting pass and the emission
    /// pass, not a reachable user-facing error.
    pub(super) fn class_member_slot(&self, type_ctx: usize, index: usize) -> i16 {
        let base = *self
            .class_member_bases
            .get(&type_ctx)
            .expect("class_member_regions did not reserve a region for a context an emitter needed");
        self.local_slots[base + index].frame_offset
    }
}

#[cfg(test)]
#[path = "../tests/lower_tests.rs"]
mod tests;
