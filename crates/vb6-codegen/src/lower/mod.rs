//! AST-to-P-code lowering: walks a `BoundModule`/`BoundProc` from vb6-sema and
//! emits the runtime P-code byte stream via the reference emitter.
//!
//! The entry point is [`lower_proc`].  It builds local/param/global frame
//! layouts (matching VB6's exact slot ordering), walks the body
//! [`ExprNode::Block`] recursively, and for each statement that can be lowered
//! builds a [`NodeArena`] sub-tree and calls [`Emitter::emit_expr`] followed
//! by the appropriate typed store.
//!
//! Unhandled constructs return [`LowerErrorKind::UnsupportedNode`] or
//! [`LowerErrorKind::UnsupportedType`] — never a silently wrong byte.

use std::cell::{Cell, RefCell};
use std::collections::{HashMap, HashSet};

use vb6_sema::sema::{
    BoundModule, BoundProc, BoundVar, BuiltinCall, ExternalClass, RuntimeArg, UnaryIntrinsic, VbaType,
    NameResolution, CompareMode,
};
use vb6_syntax::frontend::ast::{ExprArena, ExprNode, AstLit, BinOpKind, UnOpKind, DoKind, ExitKind, FileIoKind, LabelRef, OnErrorKind, ResumeTarget, Span};
use vb6_syntax::support::arena::NodeId;

use crate::bind::{LocalVar, ParamVar, ProcFrame, UdtLocal};
use crate::constants::{Code, Constant, ConstantTable, ConstantUse};
use crate::bridge::{load_store_ctx, param_frame_from_types, type_ctx, UnsupportedType};
use crate::emit::{Emitter, Storage};
use crate::module_data::DataBlock;
use crate::node::{NodeArena, NodeRef};

mod arguments;
mod assign;
mod class;
mod coerce;
mod condition;
mod data;
mod element;
mod enumerations;
mod decl;
mod expr;
mod file_io;
mod for_each;
mod frame;
mod intrinsics;
mod objects;
mod omitted;
mod position;
mod project;
mod property;
mod result;
mod temps;
mod variant_operators;

pub use temps::{TemporaryKind, TemporaryList};
pub use class::{ClassPlaces, InstancePlacements};
mod set;
mod stmt;

use stmt::*;
use variant_operators::Releases;
use for_each::{lower_for_each, ForEachParts};
use coerce::{coerce_assign_value, conversion_tag};
use result::ResultKind;
pub use data::{ModuleData, ModuleVariable, StaticData, StaticVariable};
use project::{names_procedure, Home};
pub use frame::{FrameInfo, FrameVariable, LineLabel, ProcedureFrame};

/// Errors that can arise while lowering a proc.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum LowerErrorKind {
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
    /// 64 KB limit, or the module's constants are more than their table holds.
    DataTooLarge,
    /// A numeric line label outside the range of line numbers.
    LineNumberOutOfRange,
    /// A name that more than one declaration in the same scope answers to.
    AmbiguousName,
}

impl From<UnsupportedType> for LowerErrorKind {
    fn from(_: UnsupportedType) -> Self {
        LowerErrorKind::UnsupportedType
    }
}

/// Why a module could not be lowered, and where in the source.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct LowerError {
    pub kind: LowerErrorKind,
    /// A token on the line of the error. `None` when the parser records no
    /// position for any token of the construct at fault.
    pub span: Option<Span>,
}

impl From<LowerErrorKind> for LowerError {
    /// An error that no source position belongs to.
    fn from(kind: LowerErrorKind) -> Self {
        LowerError { kind, span: None }
    }
}

impl LowerErrorKind {
    fn at(self, span: Span) -> LowerError {
        self.reported_at(position::recorded(span))
    }

    /// The error at `span`. No position is given for a limit that is found
    /// only after the construct that passes it.
    fn reported_at(self, span: Option<Span>) -> LowerError {
        let span = match self {
            Self::DataTooLarge | Self::ProcedureTooLarge | Self::LineNumberOutOfRange => None,
            _ => span,
        };
        LowerError { kind: self, span }
    }
}

/// The most bytes the code of one procedure can occupy.
const PROCEDURE_CODE_LIMIT: usize = 0xffe8;

/// The statements an `Exit` can leave.
#[derive(Clone, Copy, PartialEq, Eq)]
enum LoopKind {
    For,
    Do,
}

/// A loop being lowered.
struct LoopScope {
    kind: LoopKind,
    /// What leaves a loop that has to be told it is left; other loops are left
    /// by a plain jump.
    leave: Option<Code>,
    /// Where the offset of the loop's end is still to be written.
    exits: Vec<usize>,
}

impl LoopScope {
    fn new(kind: LoopKind, leave: Option<Code>) -> Self {
        Self { kind, leave, exits: Vec::new() }
    }
}

impl LowerCtx<'_> {
    /// Close a `For` loop: its entry and every `Exit For` inside it continue
    /// here.
    fn end_loop(&self, entry_patch: usize, out: &mut Code) {
        let end = (out.len() as u16).to_le_bytes();
        let exits = self.loops.borrow_mut().pop().map(|scope| scope.exits).unwrap_or_default();
        for patch in std::iter::once(entry_patch).chain(exits) {
            out[patch..patch + 2].copy_from_slice(&end);
        }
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
    let rewritten: Vec<_> = standard_modules
        .iter()
        .map(|module| module.map(|module| enumerations::as_long(module, standard_modules)))
        .collect();
    let project: Vec<Option<&BoundModule>> = rewritten.iter().map(|m| m.as_deref()).collect();
    let module = project
        .get(index)
        .copied()
        .flatten()
        .ok_or(LowerErrorKind::ProcIndexOutOfRange)?;
    let project = &project[..];
    let place = Place { project, module_index: Some(index), module_desc, class: None };
    lower_all(module, expr_arena, place)
}

/// The project around the module being lowered.
#[derive(Clone, Copy)]
struct Place<'m> {
    project: &'m [Option<&'m BoundModule>],
    module_index: Option<usize>,
    module_desc: u16,
    /// Set when the module being lowered is a class.
    class: Option<ClassPlaces<'m>>,
}

impl Place<'_> {
    fn alone(module_desc: u16) -> Self {
        Place { project: &[], module_index: None, module_desc, class: None }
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
    let module = enumerations::as_long(module, &[]);
    lower_all(&module, expr_arena, Place::alone(module_desc))
}

fn lower_all(
    module: &BoundModule,
    expr_arena: &ExprArena,
    place: Place,
) -> Result<ModuleCode, LowerError> {
    let mut table = ConstantTable::default();
    let data = data::module_data(module, place.project, place.class)?;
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
        if table.overflowed() {
            return Err(LowerErrorKind::DataTooLarge.into());
        }
        procs.push(ProcCode { code, constants });
    }
    let statics = StaticData { variables: statics, size: static_block.size() };
    Ok(ModuleCode { constants: table.into_entries(), procs, frames, data, statics })
}

/// Lower every procedure of class module `index` of a project. The arguments
/// are those of [`lower_module_in_project`], with the class itself at `index`.
/// In the returned data, each variable is at its offset in an instance and the
/// size is zero: a class has no data of its own.
///
/// A procedure of a class must be lowered by this and not as one of a standard
/// module, which returns and reaches its variables differently.
pub fn lower_class_module_in_project(
    standard_modules: &[Option<&BoundModule>],
    index: usize,
    expr_arena: &ExprArena,
    class: ClassPlaces,
) -> Result<ModuleCode, LowerError> {
    let rewritten: Vec<_> = standard_modules
        .iter()
        .map(|module| module.map(|module| enumerations::as_long(module, standard_modules)))
        .collect();
    let project: Vec<Option<&BoundModule>> = rewritten.iter().map(|m| m.as_deref()).collect();
    let module = project
        .get(index)
        .copied()
        .flatten()
        .ok_or(LowerErrorKind::ProcIndexOutOfRange)?;
    let place = Place {
        project: &project,
        module_index: Some(index),
        module_desc: class::INSTANCE_WORD,
        class: Some(class),
    };
    lower_all(module, expr_arena, place)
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
    let module = enumerations::as_long(module, &[]);
    let place = Place::alone(module_desc);
    let body = lower_body(&module, proc_idx, expr_arena, place, DataBlock::default())?;
    let mut table = ConstantTable::default();
    let code = table.number(body.code).0;
    if table.overflowed() {
        return Err(LowerErrorKind::DataTooLarge.into());
    }
    Ok(code)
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
    let proc = module.procs.get(proc_idx).ok_or(LowerErrorKind::ProcIndexOutOfRange)?;

    // Build the local frame directly so `Const` locals can be skipped: a const
    // occupies NO frame space (VB6 folds it to a literal at each use site), but
    // keeps an index-aligned placeholder slot so `NameResolution::Local`'s
    // `local_idx` still maps directly.
    let LocalLayout { slots: local_slots, udts, classes, static_offsets, statics, static_block } =
        layout_user_locals(module, proc_idx, static_block)?;
    let result_kind = result::ResultKind::of(module, proc)?;

    // `ParamArray` is the variadic inter-procedure-call argument mechanism (the
    // callee receives a packed array of the caller's trailing arguments); it
    // belongs to the procedure-call tier, which is out of scope. Gate it cleanly
    // rather than emit a wrong frame.
    if let Some(param) = proc.params.iter().find(|p| p.flags.param_array) {
        return Err(LowerErrorKind::UnsupportedNode.at(param.name_span));
    }
    // A class reference takes the place of an `Object`, as does a record,
    // which is passed by its address only.
    let param_types: Vec<VbaType> = proc
        .params
        .iter()
        .map(|p| match &p.vba_type {
            VbaType::UserDefined(sym) if module.class_field_info.contains_key(sym) => {
                VbaType::Object
            }
            VbaType::UserDefined(sym)
                if !p.flags.by_val
                    && matches!(
                        project::named_type(module, place.project, *sym),
                        Ok(project::NamedType::Record { .. })
                    ) =>
            {
                VbaType::Object
            }
            other => other.clone(),
        })
        .collect();
    let param_byref: Vec<bool> = proc.params.iter().map(|p| !p.flags.by_val).collect();

    let at_procedure = |kind: LowerErrorKind| kind.at(proc.name_span);
    let (mut param_slots, mut parameters_end) = param_frame_from_types(&param_types, &param_byref)
        .map_err(|e| at_procedure(e.into()))?;
    let exit = match place.class {
        Some(_) => {
            class::check_procedure(proc, expr_arena)?;
            // The result pointer follows the declared parameters.
            let exit = class::exit_code(result_kind, parameters_end).map_err(at_procedure)?;
            if result_kind.is_some() {
                parameters_end += 4;
            }
            exit
        }
        None => {
            if result_kind.is_some_and(result::ResultKind::by_reference) {
                param_slots.iter_mut().for_each(|slot| slot.frame_offset += 4);
                parameters_end += 4;
            }
            result::exit_code(result_kind).to_vec()
        }
    };
    let mut global_offsets = vec![None; module.module_vars.len()];
    for variable in data::module_data(module, place.project, place.class)?.variables {
        global_offsets[variable.var_idx] = Some(variable.offset);
    }

    let ctx = LowerCtx {
        module,
        proc,
        local_slots: RefCell::new(local_slots),
        local_udts: RefCell::new(udts),
        used_before_placed: Cell::new(false),
        local_classes: classes,
        param_slots,
        global_offsets,
        temps: RefCell::new(temps::TempPool::new(ProcFrame::new())),
        redimmed_arrays: RefCell::new(std::collections::HashSet::new()),
        labels: RefCell::new(Vec::new()),
        goto_patches: RefCell::new(Vec::new()),
        numeric_labels: RefCell::new(Vec::new()),
        wide_operands: RefCell::new(Vec::new()),
        loops: RefCell::new(Vec::new()),
        module_desc: place.module_desc,
        project: place.project,
        module_index: place.module_index,
        class: place.class,
        exit,
        static_offsets,
        line_tracking: proc_needs_line_tracking(NodeId(proc.body), expr_arena),
        line_markers: RefCell::new(Vec::new()),
        string_receiver: Cell::new(None),
        released_strings: RefCell::new(None),
        statement_releases: RefCell::new(None),
        accepted_by_val: RefCell::new(HashSet::new()),
        accepted_null_strings: RefCell::new(HashSet::new()),
        error_position: Cell::new(None),
        statement_position: Cell::new(None),
    };

    // What no statement declares, such as a function's result, comes first in
    // the frame.
    let declared = declared_names(NodeId(proc.body), expr_arena);
    for (local_idx, local) in proc.locals.iter().enumerate() {
        if !declared.contains(&local.sym_id) {
            ctx.place_local(local_idx).map_err(|e| e.at(local.name_span))?;
        }
    }

    let mut out = Code::new();
    // When the procedure needs line tracking, the table opens with a header marker
    // (0x00 + delta to the first statement marker).
    if ctx.line_tracking {
        ctx.line_markers.borrow_mut().push(out.len());
        out.extend_from_slice(&[0x00, 0x00]);
    }
    lower_block(&ctx, NodeId(proc.body), expr_arena, &mut out)
        .map_err(|kind| ctx.locate(kind))?;
    // A `ByVal` at an argument that no call took into account would be lost.
    if let Some(id) = ctx.unaccepted_by_val(NodeId(proc.body), expr_arena) {
        return Err(LowerErrorKind::UnsupportedNode.at(module.node_spans.get(id)));
    }
    if let Some(id) = ctx.unaccepted_null_string(NodeId(proc.body), expr_arena) {
        return Err(LowerErrorKind::UnsupportedNode.at(module.node_spans.get(id)));
    }
    // …and closes with a trailer marker (delta 0).
    if ctx.line_tracking {
        ctx.line_markers.borrow_mut().push(out.len());
        out.extend_from_slice(&[0x00, 0x00]);
    }
    if out.len() + ctx.exit.len() > PROCEDURE_CODE_LIMIT {
        return Err(LowerErrorKind::ProcedureTooLarge.into());
    }
    // The whole marker set is backpatched into a forward-delta chain.
    if ctx.line_tracking {
        patch_line_markers(&ctx, &mut out);
    }

    patch_goto_jumps(&ctx, &mut out)?;
    // Every procedure's p-code ends with the instruction that leaves it,
    // whatever the last statement is: after an explicit `Exit Sub` there are
    // two (`Sub Main() : Exit Sub : End Sub` is `14 14`).
    out.extend_from_slice(&ctx.exit);

    // A variable read before the statement that declares it has no slot.
    if ctx.used_before_placed.get() {
        return Err(ctx.locate(LowerErrorKind::UnsupportedNode));
    }
    let mut locals = ctx.frame_variables().map_err(at_procedure)?;
    let result = frame::take_result(&mut locals, result_kind.is_some());
    let (frame_low, temporaries) = {
        let temps = ctx.temps.borrow();
        (temps.frame_low(), temps.lists())
    };
    let frame = frame::procedure_frame(
        &ctx,
        FrameInfo {
            result,
            parameters_end,
            frame_low,
            locals,
            temporaries,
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
fn patch_line_markers(ctx: &LowerCtx, out: &mut Code) {
    let markers = ctx.line_markers.borrow();
    for w in markers.windows(2) {
        debug_assert_eq!(out[w[0]], LINE_MARKER);
        let delta = w[1] - w[0];
        out[w[0] + 1] = match u8::try_from(delta) {
            Ok(delta) => delta,
            Err(_) => {
                let delta = u16::try_from(delta).expect("the code is within its limit");
                let mut wide = ctx.wide_operands.borrow_mut();
                let index = wide.len();
                wide.push(delta);
                out[w[0]] = WIDE_LINE_MARKER;
                // The operand keeps the low byte of the index.
                index as u8
            }
        };
    }
}

/// Resolve forward/backward `GoTo` jumps now that every label's byte offset
/// is known.
fn patch_goto_jumps(ctx: &LowerCtx, out: &mut Code) -> Result<(), LowerError> {
    let labels = ctx.labels.borrow();
    for &(target, patch, position) in ctx.goto_patches.borrow().iter() {
        let off = labels
            .iter()
            .find(|(l, _)| *l == target)
            .map(|(_, o)| *o)
            .ok_or(LowerError { kind: LowerErrorKind::Unresolved, span: position })?;
        out[patch..patch + 2].copy_from_slice(&off.to_le_bytes());
    }
    Ok(())
}

/// The user-declared locals' frame bindings, all parallel to the procedure's
/// declared locals.
struct LocalLayout {
    slots: Vec<Option<LocalVar>>,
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
/// The names a body's `Dim`, `Static`, `Const` and `ReDim` statements name.
fn declared_names(body: NodeId, expr_arena: &ExprArena) -> std::collections::HashSet<u32> {
    let mut names = std::collections::HashSet::new();
    let mut pending = vec![body];
    while let Some(id) = pending.pop() {
        match expr_arena.get(id) {
            ExprNode::DimItem { name, .. } | ExprNode::ReDimItem { name, base: None, .. } => {
                names.insert(*name);
            }
            _ => {}
        }
        expr_arena.get(id).for_each_child(&mut |child| pending.push(child));
    }
    names
}

type LocalBinding = (LocalVar, Option<UdtLocal>);

/// A record local's entry in the slot list, which keeps it index-aligned; its
/// binding is in the record list.
const RECORD_SLOT: LocalVar = LocalVar { type_ctx: 0, frame_offset: 0 };

/// Lay out the `Static` locals, which live in the module's static block, and
/// resolve the class each class reference names. The other locals are placed as
/// their declarations are reached.
fn layout_user_locals(
    module: &BoundModule,
    proc_idx: usize,
    static_block: DataBlock,
) -> Result<LocalLayout, LowerError> {
    let proc = &module.procs[proc_idx];
    let n = proc.locals.len();
    let mut layout = LocalLayout {
        slots: vec![None; n],
        udts: vec![None; n],
        classes: Vec::with_capacity(n),
        static_offsets: Vec::with_capacity(n),
        statics: Vec::new(),
        static_block,
    };
    for (local_idx, v) in proc.locals.iter().enumerate() {
        let mut class = None;
        let mut static_offset = 0;
        if v.is_static {
            // Access to static records, class references, arrays and
            // fixed-length strings is not lowered.
            if matches!(v.vba_type, VbaType::UserDefined(_) | VbaType::Array(_))
                || v.fixed_string_len.is_some()
            {
                return Err(LowerErrorKind::UnsupportedType.at(v.name_span));
            }
            // Static records are refused above, so no other module is needed.
            let kind = data::variable_kind(module, &[], v).map_err(|e| e.at(v.name_span))?;
            static_offset = layout
                .static_block
                .place(&kind)
                .map_err(|e| LowerErrorKind::from(e).at(v.name_span))?;
            layout.statics.push(StaticVariable {
                proc_idx,
                local_idx,
                sym_id: v.sym_id,
                offset: static_offset,
                kind,
            });
        } else if let (false, VbaType::UserDefined(type_sym)) = (v.is_const, &v.vba_type) {
            class = module.class_field_info.get(type_sym).cloned();
        }
        layout.static_offsets.push(static_offset);
        layout.classes.push(class);
    }
    Ok(layout)
}

/// Bind one non-static local to its frame storage.
fn layout_frame_local<'m>(
    module: &'m BoundModule,
    project: &[Option<&'m BoundModule>],
    v: &BoundVar,
    frame: &mut ProcFrame,
) -> Result<LocalBinding, LowerErrorKind> {
    if let Some(n) = v.fixed_string_len {
        // The layout of an array of fixed-length strings is not implemented.
        if matches!(v.vba_type, VbaType::Array(_)) {
            return Err(LowerErrorKind::UnsupportedType);
        }
        // A fixed-length string (`As String * n`) holds an inline Unicode
        // buffer of `n` chars = 2*n bytes. A longer one is held elsewhere,
        // which is not implemented.
        if n > data::LONGEST_INLINE_STRING {
            return Err(LowerErrorKind::UnsupportedType);
        }
        let size = 2 * (n as i16);
        return Ok((frame.declare_anon_bytes(size), None));
    }
    if matches!(v.vba_type, VbaType::Array(_)) {
        return Ok((layout_array_local(module, project, v, frame)?, None));
    }
    if let VbaType::UserDefined(type_sym) = &v.vba_type {
        return layout_user_defined_local(module, project, *type_sym, frame);
    }
    let tctx = type_ctx(&v.vba_type).ok_or(LowerErrorKind::UnsupportedType)?;
    Ok((frame.declare_anon(tctx), None))
}

fn layout_array_local(
    module: &BoundModule,
    project: &[Option<&BoundModule>],
    v: &BoundVar,
    frame: &mut ProcFrame,
) -> Result<LocalVar, LowerErrorKind> {
    // A dynamic array (`Dim a()`) is a 4-byte pointer slot; the array is
    // allocated by `ReDim`.
    let Some(dims) = v.array_dims else {
        return Ok(frame.declare_anon_bytes(4));
    };
    // A fixed array keeps its descriptor in the frame (size-independent of the
    // element count, the data is on the heap): 16 bytes + 8 per dimension,
    // addressed above the data kept ahead of it, which is an interface id for
    // object elements and the element type code otherwise.
    let holds_objects = match &v.vba_type {
        VbaType::Array(element) => match element.as_ref() {
            VbaType::Object => true,
            VbaType::UserDefined(sym) if module.class_field_info.contains_key(sym) => true,
            VbaType::UserDefined(sym) => {
                project::named_type(module, project, *sym)?;
                false
            }
            _ => false,
        },
        _ => false,
    };
    let ahead: i16 = if holds_objects { 16 } else { 4 };
    let mut slot = frame.declare_anon_bytes(16 + 8 * dims as i16 + ahead);
    slot.frame_offset += ahead;
    Ok(slot)
}

/// Bind a local of a user-defined type: either a class instance or a
/// `Type...End Type` record.
fn layout_user_defined_local<'m>(
    module: &'m BoundModule,
    project: &[Option<&'m BoundModule>],
    type_sym: u32,
    frame: &mut ProcFrame,
) -> Result<LocalBinding, LowerErrorKind> {
    if module.class_field_info.contains_key(&type_sym) {
        // A class-instance local (`Dim o As New ClassName`): a plain
        // 4-byte object reference (ctx 0 — the same "Object/untyped
        // pointer" frame class already mapped in bridge.rs::type_ctx),
        // NOT an embedded struct like a UDT — the field's storage lives
        // in the (separately allocated) object instance, reached via the
        // vtable-dispatch mechanism (emit/reference.rs's class-member
        // path), not a frame offset. The slot list keeps an
        // index-aligned slot; the real binding lives in the class list.
        return Ok((frame.declare_anon(0), None));
    }
    // A `Type...End Type`-typed local: lay out one frame slot sized for
    // every declared field (uniform-size fields only — see
    // `ProcFrame::declare_udt_local`). The slot list keeps an
    // index-aligned placeholder; the real binding lives in the UDT list.
    let project::NamedType::Record { decl, .. } = project::named_type(module, project, type_sym)?
    else {
        return Err(LowerErrorKind::Unresolved);
    };
    // The layout of a record with a fixed-length string or an array inside is
    // not implemented.
    if decl.members.iter().any(|m| m.fixed_string_len.is_some() || m.array_dims.is_some()) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let field_ctxs: Vec<usize> = decl
        .members
        .iter()
        .map(|m| type_ctx(&m.vba_type).ok_or(LowerErrorKind::UnsupportedType))
        .collect::<Result<_, _>>()?;
    // The frame keeps a record as it is laid out anywhere else, so that a
    // procedure it is passed to finds the members.
    let layout = data::record_layout(module, project, type_sym)?;
    let offsets = layout
        .fields
        .iter()
        .map(|&(offset, _)| i16::try_from(offset))
        .collect::<Result<Vec<_>, _>>()
        .map_err(|_| LowerErrorKind::DataTooLarge)?;
    let sizes = field_ctxs
        .iter()
        .zip(&layout.fields)
        .map(|(&ctx, &(_, size))| if ctx == 10 { 16 } else { size })
        .collect();
    let total = i16::try_from(u32::from(layout.size).next_multiple_of(4))
        .map_err(|_| LowerErrorKind::DataTooLarge)?;
    let udt = frame.declare_anon_record(offsets, sizes, total);
    Ok((RECORD_SLOT, Some(udt)))
}

// ── Internal lowering context ─────────────────────────────────────────────────

struct LowerCtx<'m> {
    module: &'m BoundModule,
    /// The project's standard modules by index; empty for a module lowered
    /// alone.
    project: &'m [Option<&'m BoundModule>],
    module_index: Option<usize>,
    proc: &'m BoundProc,
    local_slots: RefCell<Vec<Option<LocalVar>>>,
    /// A `Type...End Type`-typed local's UDT binding, parallel to
    /// `local_slots` (`None` for every non-UDT local).
    local_udts: RefCell<Vec<Option<UdtLocal>>>,
    /// Set when a slot was asked for before its declaration placed it.
    used_before_placed: Cell<bool>,
    /// A class-instance local's field list, parallel to `local_slots` (`None`
    /// for every non-class local).
    local_classes: Vec<Option<ExternalClass>>,
    param_slots: Vec<ParamVar>,
    /// Data offset of each module variable; `None` for a `Const`.
    global_offsets: Vec<Option<u16>>,
    /// The frame cursor past the locals and the temporaries taken from it.
    temps: RefCell<temps::TempPool>,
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
    /// Label jumps to fill in: the target, the operand's offset and the
    /// position of the jumping statement.
    goto_patches: RefCell<Vec<(LabelRef, usize, Option<Span>)>>,
    /// Where the error being returned is, once the innermost statement or
    /// expression it passed through has said.
    error_position: Cell<Option<Option<Span>>>,
    /// Where the statement being lowered starts.
    statement_position: Cell<Option<Span>>,
    /// Numeric labels in the order the code first mentions them.
    numeric_labels: RefCell<Vec<(LabelRef, Option<Span>)>>,
    /// Values of operands too wide for their instruction, by index.
    wide_operands: RefCell<Vec<u16>>,
    /// The loops around the statement being lowered, innermost last.
    loops: RefCell<Vec<LoopScope>>,
    /// Compiled module-object descriptor word (used to address module globals and
    /// per-procedure static storage).
    /// Set when the module being lowered is a class.
    class: Option<ClassPlaces<'m>>,
    /// The instruction that leaves the procedure being lowered.
    exit: Vec<u8>,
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
    /// The value of the assignment to a `String` variable being lowered: the
    /// one place where a new string made by `CStr` is handed over. Anywhere
    /// else it has to be kept in a temporary and released.
    string_receiver: Cell<Option<NodeId>>,
    /// Set while lowering a statement that releases the `String`s it reads
    /// from class instances: the temporaries holding them, in the order read.
    released_strings: RefCell<Option<Vec<i16>>>,
    /// Set while lowering a condition or an assignment of a number: the
    /// temporaries of the strings its operators are given, released once it
    /// has its value.
    statement_releases: RefCell<Option<Releases>>,
    /// The arguments written with `ByVal` that a call has passed accordingly.
    accepted_by_val: RefCell<HashSet<NodeId>>,
    /// The uses of no string at all that are implemented where they stand.
    accepted_null_strings: RefCell<HashSet<NodeId>>,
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
        self.local_udts.borrow()[idx].clone()
    }
    /// Give a local its place in the frame. It is taken when the declaring
    /// statement is reached, after the temporaries of the statements before it.
    /// `Static` and `Const` locals take none.
    fn place_local(&self, idx: usize) -> Result<(), LowerErrorKind> {
        let local = &self.proc.locals[idx];
        if local.is_static || local.is_const || self.is_placed(idx) {
            return Ok(());
        }
        let (slot, udt) =
            layout_frame_local(self.module, self.project, local, self.temps.borrow_mut().frame_mut())?;
        self.local_slots.borrow_mut()[idx] = Some(slot);
        self.local_udts.borrow_mut()[idx] = udt;
        Ok(())
    }
    /// The error with the position noted for it.
    fn accept_by_val(&self, id: NodeId) {
        self.accepted_by_val.borrow_mut().insert(id);
    }

    /// The first argument under `root`, in source order, whose `ByVal` no call
    /// accepted.
    fn unaccepted_by_val(&self, root: NodeId, expr_arena: &ExprArena) -> Option<NodeId> {
        let accepted = self.accepted_by_val.borrow();
        let mut stack = vec![root];
        while let Some(id) = stack.pop() {
            if self.module.node_spans.is_by_val(id) && !accepted.contains(&id) {
                return Some(id);
            }
            let first_child = stack.len();
            expr_arena.get(id).for_each_child(&mut |child| stack.push(child));
            stack[first_child..].reverse();
        }
        None
    }

    fn locate(&self, kind: LowerErrorKind) -> LowerError {
        kind.reported_at(self.error_position.get().flatten())
    }
    fn is_placed(&self, idx: usize) -> bool {
        self.local_slots.borrow()[idx].is_some()
    }
    fn local_slot(&self, idx: usize) -> Result<LocalVar, LowerErrorKind> {
        self.local_slots.borrow()[idx].ok_or_else(|| {
            self.used_before_placed.set(true);
            LowerErrorKind::UnsupportedNode
        })
    }
    /// The locals that own frame storage, once all are placed.
    fn frame_variables(&self) -> Result<Vec<FrameVariable>, LowerErrorKind> {
        let slots = self.local_slots.borrow();
        let udts = self.local_udts.borrow();
        frame::frame_variables(self.proc, &slots, &udts).ok_or(LowerErrorKind::UnsupportedNode)
    }
    fn local_class(&self, idx: usize) -> Option<&ExternalClass> {
        self.local_classes[idx].as_ref()
    }
    fn param_type(&self, idx: usize) -> &VbaType {
        &self.proc.params[idx].vba_type
    }
    /// The offset of a module variable in the module's data, or of a class's
    /// variable in an instance.
    fn global_offset(&self, idx: usize) -> Result<u16, LowerErrorKind> {
        if self.class.is_some() && !class::variable_supported(self.module, idx) {
            return Err(LowerErrorKind::UnsupportedType);
        }
        self.global_offsets[idx].ok_or(LowerErrorKind::Unresolved)
    }

    /// A temporary for the current statement; see [`temps::TempPool::take`].
    pub(super) fn take_temp(&self, type_ctx: usize, owns: bool) -> i16 {
        self.temps.borrow_mut().take(type_ctx, owns)
    }

    /// How many of the temporaries `releases` lists hold something to
    /// release.
    pub(super) fn owned_in(&self, releases: &variant_operators::Releases) -> usize {
        let temps = self.temps.borrow();
        let variants = releases.variants.iter().filter(|&&t| !temps.is_plain_variant(t));
        releases.strings.len() + releases.objects.len() + variants.count()
    }

    /// How many temporaries the current statement has listed for release.
    pub(super) fn listed_releases(&self) -> usize {
        self.statement_releases.borrow().as_ref().map_or(0, |r| self.owned_in(r))
    }

    /// How many array locks the current statement has to undo.
    pub(super) fn listed_locks(&self) -> usize {
        self.statement_releases.borrow().as_ref().map_or(0, |r| r.locks.len())
    }

    /// How many temporaries holding something to release the current
    /// statement has taken.
    pub(super) fn owned_temps_taken(&self) -> usize {
        self.temps.borrow().owned_taken_by_statement()
    }

    /// How many temporaries the current statement has taken.
    pub(super) fn temps_taken(&self) -> usize {
        self.temps.borrow().taken_by_statement()
    }
}

#[cfg(test)]
#[path = "../tests/lower_tests.rs"]
mod tests;
