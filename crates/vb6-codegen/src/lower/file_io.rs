//! File I/O statements: `Open`, `Close`, `Print #`, `Write #`, `Input #`,
//! `Line Input #`, `Get`, `Put`, `Seek`, `Lock`, `Unlock`, `Width #`, `Name`.

use vb6_syntax::frontend::ast::{PrintItemKind, PrintSeparator};

use super::*;
use super::assign::emit_concat_operands;
use super::decl::*;
use super::expr::*;
use super::intrinsics::emit_temp_release_list;

const INTEGER: u16 = 6;
const LONG: u16 = 8;

pub(super) fn lower_file_io(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Vec<u8>,
) -> Result<(), LowerError> {
    let ExprNode::FileIoStmt { kind, channel, args, open_mode, open_flags, .. } = expr_arena.get(node_id) else {
        return Err(LowerError::UnsupportedNode);
    };
    // Only `Close` and `Name` come without a channel; a `Print` without one is
    // the drawing method of a form or printer, not a file statement.
    let channel = *channel;
    let numbered = || channel.ok_or(LowerError::UnsupportedNode);
    match kind {
        FileIoKind::Close => lower_close(ctx, args, expr_arena, out),
        FileIoKind::Name => lower_rename(ctx, args, expr_arena, out),
        FileIoKind::Open => lower_open(ctx, numbered()?, args, [*open_mode, *open_flags], expr_arena, out),
        FileIoKind::Print => lower_output(ctx, [0xff, 0x0e], numbered()?, args, expr_arena, out),
        FileIoKind::Write => lower_output(ctx, [0xff, 0x0f], numbered()?, args, expr_arena, out),
        FileIoKind::Input => lower_input(ctx, numbered()?, args, expr_arena, out),
        FileIoKind::LineInput => lower_line_input(ctx, numbered()?, args, expr_arena, out),
        FileIoKind::Get => lower_record_io(ctx, false, numbered()?, args, expr_arena, out),
        FileIoKind::Put => lower_record_io(ctx, true, numbered()?, args, expr_arena, out),
        FileIoKind::Seek => lower_seek(ctx, numbered()?, args, expr_arena, out),
        FileIoKind::Lock => lower_lock(ctx, false, numbered()?, args, expr_arena, out),
        FileIoKind::Unlock => lower_lock(ctx, true, numbered()?, args, expr_arena, out),
        FileIoKind::Width => unimplemented!("Width #: call the runtime library's Width procedure with the channel and width"),
    }
}

// ── Operands ─────────────────────────────────────────────────────────────────

fn emit_tree(ctx: &LowerCtx, arena: &NodeArena, root: NodeRef) -> Vec<u8> {
    let mut emitter = Emitter::new(arena);
    if let Some(symbol) = ctx.member_symbol.borrow_mut().take() {
        emitter = emitter.with_symbol_context(symbol);
    }
    emitter.emit_expr(root, 0);
    emitter.into_bytes()
}

/// Whether evaluating `node` creates an owned temporary (a concatenation, or a
/// string or Variant result of a call) that must be released after the statement.
fn creates_temp(module: &BoundModule, node: NodeId, expr_arena: &ExprArena) -> bool {
    match module.builtins.get(&node.0) {
        Some(BuiltinCall::RtcString { .. }) | Some(BuiltinCall::Convert(VbaType::String)) => return true,
        _ => {}
    }
    match expr_arena.get(node) {
        ExprNode::BinOp { op: BinOpKind::Cat, .. } => return true,
        ExprNode::Call { func, .. } => {
            if let Some(NameResolution::Proc(_)) = module.resolutions.get(&func.0) {
                if matches!(module.types.get(&node.0), Some(VbaType::String | VbaType::Variant) | None) {
                    return true;
                }
            }
        }
        _ => {}
    }
    let mut found = false;
    expr_arena.get(node).for_each_child(&mut |child| {
        found = found || creates_temp(module, child, expr_arena);
    });
    found
}

/// A value consumed by the statement without creating a temporary.
fn lower_plain_value(
    ctx: &LowerCtx,
    node: NodeId,
    expr_arena: &ExprArena,
) -> Result<Vec<u8>, LowerError> {
    let node = unwrap_parens(node, expr_arena);
    if creates_temp(ctx.module, node, expr_arena) {
        unimplemented!("file statement value: keep a call's string or Variant result in a temporary");
    }
    // A property read through a class instance is a call with its own temporaries.
    if let ExprNode::MemberAccess { base, .. } = expr_arena.get(node) {
        if member_access_base_is_class(ctx.module, *base) {
            unimplemented!("file statement value: property read with its temporaries");
        }
    }
    let mut arena = NodeArena::new();
    let root = lower_expr(ctx, node, expr_arena, &mut arena)?;
    Ok(emit_tree(ctx, &arena, root))
}

/// A value converted to the numeric type `target` the statement's operand takes.
fn lower_numeric(
    ctx: &LowerCtx,
    node: NodeId,
    target: u16,
    expr_arena: &ExprArena,
) -> Result<Vec<u8>, LowerError> {
    let node = unwrap_parens(node, expr_arena);
    if creates_temp(ctx.module, node, expr_arena) {
        unimplemented!("file statement number: keep a call's string or Variant result in a temporary");
    }
    let mut arena = NodeArena::new();
    let root = lower_expr_coerced(ctx, node, expr_arena, &mut arena, Some(target))?;
    let raw = *arena.get(root);
    let root = match raw.opcode() {
        // An integer constant takes the operand's type directly.
        1 => {
            let value = raw.w[4] as i32;
            if target == INTEGER && i16::try_from(value).is_err() {
                return Err(LowerError::UnsupportedType);
            }
            arena.alloc(NodeArena::node(1, target, value as u32, 0, 0, 0))
        }
        // A constant of any other type is converted at compile time.
        2 | 3 | 0x79 => unimplemented!("convert a non-integer constant to the operand's type at compile time"),
        _ => {
            if !ctx.module.types.contains_key(&node.0) {
                return Err(LowerError::UnsupportedType);
            }
            coerce_assign_value(ctx, node, root, Some(target), &mut arena)
        }
    };
    Ok(emit_tree(ctx, &arena, root))
}

fn is_constant(ctx: &LowerCtx, node: NodeId, expr_arena: &ExprArena) -> bool {
    match ctx.module.resolutions.get(&node.0) {
        Some(NameResolution::Local { local_idx, .. }) => ctx.proc.locals[*local_idx].is_const,
        Some(NameResolution::ModuleVar(idx)) => ctx.module.module_vars[*idx].is_const,
        _ => matches!(expr_arena.get(node), ExprNode::Literal { .. }),
    }
}

/// The number of string temporaries a string operand takes: a concatenation
/// keeps its intermediate results and the final one; a number converted to a
/// string keeps the converted string.
fn string_operand_temps(
    module: &BoundModule,
    proc: &BoundProc,
    node: NodeId,
    expr_arena: &ExprArena,
    converts: bool,
) -> usize {
    let node = unwrap_parens(node, expr_arena);
    if matches!(expr_arena.get(node), ExprNode::BinOp { op: BinOpKind::Cat, .. }) {
        let mut ops = Vec::new();
        flatten_concat(node, expr_arena, &mut ops);
        concat_chain_temps(module, proc, &ops) + 1
    } else {
        usize::from(converts && !matches!(module.types.get(&node.0), Some(VbaType::String) | None))
    }
}

/// The string temporaries a file statement takes.
pub(super) fn file_io_string_temps(
    module: &BoundModule,
    proc: &BoundProc,
    node_id: NodeId,
    expr_arena: &ExprArena,
) -> usize {
    let ExprNode::FileIoStmt { kind, args, .. } = expr_arena.get(node_id) else {
        return 0;
    };
    let count = |node: NodeId, converts| string_operand_temps(module, proc, node, expr_arena, converts);
    match kind {
        FileIoKind::Open => args.first().map_or(0, |&path| count(path, true)),
        FileIoKind::Name => args.iter().map(|&path| count(path, true)).sum(),
        FileIoKind::Print | FileIoKind::Write => args
            .iter()
            .map(|&item| match expr_arena.get(item) {
                ExprNode::PrintItem { kind: PrintItemKind::Value, value: Some(value), .. } => count(*value, false),
                _ => 0,
            })
            .sum(),
        _ => 0,
    }
}

/// A string operand. A concatenation, or (when `converts`) a number turned into
/// a string, is kept in temporaries whose offsets are added to `temps`.
fn lower_string(
    ctx: &LowerCtx,
    node: NodeId,
    converts: bool,
    expr_arena: &ExprArena,
    temps: &mut Vec<i16>,
) -> Result<Vec<u8>, LowerError> {
    let node = unwrap_parens(node, expr_arena);
    let mut out = Vec::new();
    if matches!(expr_arena.get(node), ExprNode::BinOp { op: BinOpKind::Cat, .. }) {
        let mut ops = Vec::new();
        flatten_concat(node, expr_arena, &mut ops);
        let supported = ops.iter().all(|&op| {
            !creates_temp(ctx.module, op, expr_arena)
                && !matches!(
                    ctx.module.types.get(&op.0),
                    Some(VbaType::Variant | VbaType::Object | VbaType::UserDefined(_) | VbaType::Array(_))
                )
        });
        // Two adjacent constants are joined at compile time.
        if !supported || (is_constant(ctx, ops[0], expr_arena) && is_constant(ctx, ops[1], expr_arena)) {
            unimplemented!("concatenation with a constant pair, Variant, object or call operand as a file statement string");
        }
        temps.extend(emit_concat_operands(ctx, &ops, expr_arena, &mut out)?);
        temps.push(alloc_concat_temp(ctx, &mut out));
        return Ok(out);
    }
    match ctx.module.types.get(&node.0) {
        Some(VbaType::String) => {
            if fixed_length(ctx, node).is_some() {
                unimplemented!("copy a fixed-length string into a temporary for a file statement");
            }
            lower_plain_value(ctx, node, expr_arena)
        }
        Some(
            VbaType::Byte | VbaType::Integer | VbaType::Long | VbaType::Single | VbaType::Double
            | VbaType::Currency | VbaType::Date | VbaType::Boolean,
        ) if converts && !is_constant(ctx, node, expr_arena) => {
            emit_concat_operand(ctx, node, expr_arena, &mut out)?;
            temps.push(alloc_concat_temp(ctx, &mut out));
            Ok(out)
        }
        _ => unimplemented!("convert a constant, Variant or object operand to a file statement string"),
    }
}

/// The declared length of a fixed-length string variable.
fn fixed_length(ctx: &LowerCtx, node: NodeId) -> Option<u16> {
    match ctx.module.resolutions.get(&node.0)? {
        NameResolution::Local { local_idx, .. } => ctx.proc.locals[*local_idx].fixed_string_len,
        NameResolution::ModuleVar(idx) => ctx.module.module_vars[*idx].fixed_string_len,
        _ => None,
    }
}

/// The declared type of the plain variable `node` names.
fn variable_type<'a>(ctx: &'a LowerCtx, node: NodeId, expr_arena: &ExprArena) -> Result<&'a VbaType, LowerError> {
    // Only a plain name is supported: an array element or a member needs its own
    // address computation, and any other expression a temporary copy.
    if !matches!(expr_arena.get(node), ExprNode::NameRef { .. }) {
        unimplemented!("address of an array element, member or temporary copy of an expression");
    }
    match ctx.module.resolutions.get(&node.0).ok_or(LowerError::Unresolved)? {
        NameResolution::Local { local_idx, .. } => {
            let local = &ctx.proc.locals[*local_idx];
            if local.is_const || local.array_dims.is_some() {
                unimplemented!("file statement operand that is a constant copy or a whole array");
            }
            Ok(&local.vba_type)
        }
        NameResolution::Param { param_idx, .. } => {
            if ctx.proc.params[*param_idx].flags.is_array {
                unimplemented!("file statement operand that is a whole array");
            }
            Ok(ctx.param_type(*param_idx))
        }
        NameResolution::ModuleVar(idx) => {
            let var = &ctx.module.module_vars[*idx];
            if var.is_const || var.array_dims.is_some() {
                unimplemented!("file statement operand that is a constant copy or a whole array");
            }
            Ok(&var.vba_type)
        }
        _ => Err(LowerError::UnsupportedNode),
    }
}

/// Push the address of the plain variable `node` names.
fn variable_address(ctx: &LowerCtx, node: NodeId, expr_arena: &ExprArena) -> Result<Vec<u8>, LowerError> {
    variable_type(ctx, node, expr_arena)?;
    let mut out = Vec::new();
    match ctx.module.resolutions.get(&node.0).ok_or(LowerError::Unresolved)? {
        NameResolution::Local { local_idx, .. } => {
            if ctx.proc.locals[*local_idx].is_static {
                emit_static_access(ctx, &mut out, &[0x06], ctx.static_offsets[*local_idx]);
            } else {
                out.push(0x04);
                out.extend_from_slice(&ctx.local_slots[*local_idx].frame_offset.to_le_bytes());
            }
        }
        NameResolution::Param { param_idx, .. } => {
            let slot = &ctx.param_slots[*param_idx];
            // A ByRef slot already holds the address.
            out.push(if slot.byref { 0x6c } else { 0x04 });
            out.extend_from_slice(&slot.frame_offset.to_le_bytes());
        }
        NameResolution::ModuleVar(idx) => {
            let slot = &ctx.global_slots[*idx];
            out.push(0x07);
            out.extend_from_slice(&slot.module_desc.to_le_bytes());
            out.extend_from_slice(&slot.field_offset.to_le_bytes());
        }
        _ => return Err(LowerError::UnsupportedNode),
    }
    Ok(out)
}

/// Push a Long constant.
fn push_long(out: &mut Vec<u8>, value: i32) {
    out.push(0xf5);
    out.extend_from_slice(&value.to_le_bytes());
}

/// Add a constant-table entry, or find the equal one already there.
fn intern_entry(ctx: &LowerCtx, entry: ModuleConstEntry) -> u16 {
    let mut pool = ctx.const_pool.borrow_mut();
    if let Some(i) = pool.iter().position(|p| *p == entry) {
        return i as u16;
    }
    pool.push(entry);
    ctx.call_next.set(ctx.call_next.get() + 1);
    (pool.len() - 1) as u16
}

// ── Statements ───────────────────────────────────────────────────────────────

/// `Open`: path, channel, record length (-1 when not given), then the mode and
/// the access/lock byte.
fn lower_open(
    ctx: &LowerCtx,
    channel: NodeId,
    args: &[NodeId],
    operands: [u8; 2],
    expr_arena: &ExprArena,
    out: &mut Vec<u8>,
) -> Result<(), LowerError> {
    let &path = args.first().ok_or(LowerError::UnsupportedNode)?;
    let mut temps = Vec::new();
    out.extend(lower_string(ctx, path, true, expr_arena, &mut temps)?);
    out.extend(lower_numeric(ctx, channel, INTEGER, expr_arena)?);
    match args.get(1) {
        Some(&length) => out.extend(lower_numeric(ctx, length, INTEGER, expr_arena)?),
        None => out.extend_from_slice(&[0xf4, 0xff]),
    }
    out.extend_from_slice(&[0xfe, 0x5d, operands[0], operands[1]]);
    emit_temp_release_list(&temps, out);
    Ok(())
}

/// `Close`: with no channel every file is closed; otherwise the listed channels
/// are closed one by one, the last listed first.
fn lower_close(
    ctx: &LowerCtx,
    channels: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Vec<u8>,
) -> Result<(), LowerError> {
    if channels.is_empty() {
        out.extend_from_slice(&[0xfd, 0x3e]);
        return Ok(());
    }
    for &channel in channels.iter().rev() {
        out.extend(lower_numeric(ctx, channel, INTEGER, expr_arena)?);
        out.extend_from_slice(&[0xfd, 0x3d]);
    }
    Ok(())
}

fn lower_rename(
    ctx: &LowerCtx,
    paths: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Vec<u8>,
) -> Result<(), LowerError> {
    let &[old, new] = paths else {
        return Err(LowerError::UnsupportedNode);
    };
    // Temporaries are taken for the old path before the new one.
    let mut temps = Vec::new();
    out.extend(lower_string(ctx, old, true, expr_arena, &mut temps)?);
    out.extend(lower_string(ctx, new, true, expr_arena, &mut temps)?);
    out.extend_from_slice(&[0xfb, 0xfb]);
    emit_temp_release_list(&temps, out);
    Ok(())
}

fn lower_seek(
    ctx: &LowerCtx,
    channel: NodeId,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Vec<u8>,
) -> Result<(), LowerError> {
    let &[position] = args else {
        return Err(LowerError::UnsupportedNode);
    };
    out.extend(lower_numeric(ctx, channel, INTEGER, expr_arena)?);
    out.extend(lower_numeric(ctx, position, LONG, expr_arena)?);
    out.extend_from_slice(&[0xfb, 0xfa]);
    Ok(())
}

/// `Lock` / `Unlock`: channel, first and last record. The operand's bits are:
/// 1 unlock, 2 a `To` bound was written, 4 a single record.
fn lower_lock(
    ctx: &LowerCtx,
    unlock: bool,
    channel: NodeId,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Vec<u8>,
) -> Result<(), LowerError> {
    let written = |index: usize| {
        args.get(index).copied().filter(|&a| !matches!(expr_arena.get(a), ExprNode::MissingArg))
    };
    let (first, last) = (written(0), written(1));
    let mut flags = u8::from(unlock);
    if last.is_some() {
        flags |= 2;
    } else if first.is_some() {
        flags |= 4;
    }
    out.extend(lower_numeric(ctx, channel, INTEGER, expr_arena)?);
    match first {
        Some(first) => out.extend(lower_numeric(ctx, first, LONG, expr_arena)?),
        None => push_long(out, 1),
    }
    match last {
        Some(last) => out.extend(lower_numeric(ctx, last, LONG, expr_arena)?),
        None => push_long(out, 0),
    }
    out.extend_from_slice(&[0xfe, 0x5e, flags, 0]);
    Ok(())
}

fn lower_line_input(
    ctx: &LowerCtx,
    channel: NodeId,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Vec<u8>,
) -> Result<(), LowerError> {
    let &[target] = args else {
        return Err(LowerError::UnsupportedNode);
    };
    let read = match variable_type(ctx, target, expr_arena)? {
        VbaType::String if fixed_length(ctx, target).is_none() => 0xc0,
        VbaType::Variant => 0xbf,
        VbaType::String => unimplemented!("Line Input into a fixed-length string: read a temporary and copy it back"),
        _ => return Err(LowerError::UnsupportedType),
    };
    out.extend(lower_numeric(ctx, channel, INTEGER, expr_arena)?);
    out.extend(variable_address(ctx, target, expr_arena)?);
    out.extend_from_slice(&[0xfc, read]);
    Ok(())
}

/// The code of a type in an item list, and the bytes its value takes on the stack.
fn item_type(ty: &VbaType) -> Result<(u8, u16), LowerError> {
    Ok(match ty {
        VbaType::Byte => (0x11, 4),
        VbaType::Integer => (0x02, 4),
        VbaType::Long => (0x03, 4),
        VbaType::Single => (0x04, 4),
        VbaType::Double => (0x05, 8),
        VbaType::Currency => (0x06, 8),
        VbaType::Date => (0x07, 8),
        VbaType::Boolean => (0x0b, 4),
        VbaType::String => (0x08, 4),
        // Passed by address.
        VbaType::Variant => (0x0c, 4),
        VbaType::Object => unimplemented!("object in an item list: go through its default member"),
        _ => return Err(LowerError::UnsupportedType),
    })
}

/// Emit the statement opcode shared by the item-list statements: the list's
/// constant-table entry (a count and one code byte per item) and the number of
/// bytes to drop: the list's address, the channel and the values.
fn emit_item_list_op(ctx: &LowerCtx, op: [u8; 2], codes: &[u8], value_bytes: u16, out: &mut Vec<u8>) {
    let mut list = (codes.len() as u16).to_le_bytes().to_vec();
    list.extend_from_slice(codes);
    let index = intern_entry(ctx, ModuleConstEntry::ItemList(list));
    out.extend_from_slice(&op);
    out.extend_from_slice(&index.to_le_bytes());
    out.extend_from_slice(&(value_bytes + 8).to_le_bytes());
}

const SEMICOLON: u8 = 0x40;
const END_OF_LINE: u8 = 0x80;
const SPC: u8 = 0x20;
const TAB: u8 = 0x21;

/// One `Print #` / `Write #` entry: the codes it adds to the list, and the value
/// it pushes.
struct OutputItem {
    codes: Vec<u8>,
    value: Option<(NodeId, u16)>,
    /// `Spc`/`Tab(n)`: the value is converted to Integer.
    position: bool,
}

fn output_item(ctx: &LowerCtx, index: usize, item: NodeId, expr_arena: &ExprArena) -> Result<OutputItem, LowerError> {
    let &ExprNode::PrintItem { kind, value, separator } = expr_arena.get(item) else {
        return Err(LowerError::UnsupportedNode);
    };
    let separator_bits = match separator {
        PrintSeparator::Comma => 0,
        PrintSeparator::Semicolon => SEMICOLON,
        PrintSeparator::End => END_OF_LINE,
    };
    // An entry with no value of its own: a comma moves to the next zone, a
    // semicolon does nothing, the end of the statement ends the line.
    let empty_entry = |ends_line: bool| match separator {
        PrintSeparator::Comma => Some(0),
        PrintSeparator::Semicolon => None,
        PrintSeparator::End => ends_line.then_some(END_OF_LINE),
    };
    let mut codes = Vec::new();
    let mut pushed = None;
    match (kind, value) {
        (PrintItemKind::Value, Some(value)) => {
            let value = unwrap_parens(value, expr_arena);
            let ty = ctx.module.types.get(&value.0).ok_or(LowerError::UnsupportedType)?;
            let (code, bytes) = item_type(ty)?;
            codes.push(code | separator_bits);
            pushed = Some((value, bytes));
        }
        // The end of a statement that follows a separator writes nothing.
        (PrintItemKind::Value, None) => codes.extend(empty_entry(index == 0)),
        (PrintItemKind::Spc, Some(value)) => {
            codes.push(SPC | SEMICOLON);
            codes.extend(empty_entry(true));
            pushed = Some((value, 4));
        }
        (PrintItemKind::Tab, Some(value)) => {
            codes.push(TAB | SEMICOLON);
            codes.extend(empty_entry(true));
            pushed = Some((value, 4));
        }
        // `Tab` without a column is a move to the next zone.
        (PrintItemKind::Tab, None) => {
            codes.push(0);
            codes.extend(empty_entry(true));
        }
        (PrintItemKind::Spc, None) => return Err(LowerError::UnsupportedNode),
    }
    Ok(OutputItem { codes, value: pushed, position: kind != PrintItemKind::Value })
}

/// `Print #` / `Write #`: the values are pushed last first, then the channel.
fn lower_output(
    ctx: &LowerCtx,
    op: [u8; 2],
    channel: NodeId,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Vec<u8>,
) -> Result<(), LowerError> {
    let items: Vec<OutputItem> = args
        .iter()
        .enumerate()
        .map(|(i, &item)| output_item(ctx, i, item, expr_arena))
        .collect::<Result<_, _>>()?;

    // Temporaries are assigned in source order, though the code runs last first.
    let mut temp_bases = Vec::with_capacity(items.len());
    let mut next_temp = ctx.concat_next.get();
    for item in &items {
        temp_bases.push(next_temp);
        if let (Some((value, _)), false) = (item.value, item.position) {
            next_temp += string_operand_temps(ctx.module, ctx.proc, value, expr_arena, false);
        }
    }
    let mut temps = vec![Vec::new(); items.len()];
    for (i, item) in items.iter().enumerate().rev() {
        let Some((value, _)) = item.value else {
            continue;
        };
        ctx.concat_next.set(temp_bases[i]);
        let ty = ctx.module.types.get(&value.0);
        let bytes = if item.position {
            lower_numeric(ctx, value, INTEGER, expr_arena)?
        } else if matches!(ty, Some(VbaType::Variant)) {
            variable_address(ctx, value, expr_arena)?
        } else if matches!(ty, Some(VbaType::String)) {
            lower_string(ctx, value, false, expr_arena, &mut temps[i])?
        } else {
            lower_plain_value(ctx, value, expr_arena)?
        };
        out.extend(bytes);
    }
    ctx.concat_next.set(next_temp);
    out.extend(lower_numeric(ctx, channel, INTEGER, expr_arena)?);

    let codes: Vec<u8> = items.iter().flat_map(|item| item.codes.iter().copied()).collect();
    let value_bytes = items.iter().filter_map(|item| item.value.map(|(_, bytes)| bytes)).sum();
    emit_item_list_op(ctx, op, &codes, value_bytes, out);
    emit_temp_release_list(&temps.concat(), out);
    Ok(())
}

/// `Input #`: the variables' addresses are pushed last first, then the channel.
fn lower_input(
    ctx: &LowerCtx,
    channel: NodeId,
    targets: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Vec<u8>,
) -> Result<(), LowerError> {
    let mut codes = Vec::with_capacity(targets.len());
    for &target in targets {
        let ty = variable_type(ctx, target, expr_arena)?;
        if fixed_length(ctx, target).is_some() {
            unimplemented!("Input into a fixed-length string: read a temporary and copy it back");
        }
        codes.push(item_type(ty)?.0);
    }
    for &target in targets.iter().rev() {
        out.extend(variable_address(ctx, target, expr_arena)?);
    }
    out.extend(lower_numeric(ctx, channel, INTEGER, expr_arena)?);
    emit_item_list_op(ctx, [0xff, 0x10], &codes, 4 * targets.len() as u16, out);
    Ok(())
}

/// `Get` / `Put`: channel, record number if written, the variable's address and
/// its length (0 a variable-length string, -1 a Variant).
fn lower_record_io(
    ctx: &LowerCtx,
    put: bool,
    channel: NodeId,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Vec<u8>,
) -> Result<(), LowerError> {
    let (record, variable) = match *args {
        [variable] => (None, variable),
        [record, variable] => (Some(record), variable),
        _ => return Err(LowerError::UnsupportedNode),
    };
    let ty = variable_type(ctx, variable, expr_arena)?;
    let fixed = fixed_length(ctx, variable);
    let length: i32 = match ty {
        VbaType::Byte => 1,
        VbaType::Integer | VbaType::Boolean => 2,
        VbaType::Long | VbaType::Single => 4,
        VbaType::Double | VbaType::Currency | VbaType::Date => 8,
        VbaType::String => fixed.map_or(0, i32::from),
        VbaType::Variant => -1,
        VbaType::UserDefined(_) => unimplemented!("Get/Put of a record: its size or layout description"),
        // Objects cannot be read or written.
        _ => return Err(LowerError::UnsupportedType),
    };
    out.extend(lower_numeric(ctx, channel, INTEGER, expr_arena)?);
    if let Some(record) = record {
        out.extend(lower_numeric(ctx, record, LONG, expr_arena)?);
    }
    out.extend(variable_address(ctx, variable, expr_arena)?);
    push_long(out, length);
    let with_record = u8::from(record.is_some());
    if fixed.is_some() {
        out.extend_from_slice(&[0xff, if put { 0x14 } else { 0x12 } + with_record]);
    } else {
        out.extend_from_slice(&[0xfc, if put { 0x77 } else { 0x75 } + with_record]);
    }
    Ok(())
}
