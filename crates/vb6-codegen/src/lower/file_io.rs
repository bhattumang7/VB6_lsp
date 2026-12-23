//! File I/O statements: `Open`, `Close`, `Print #`, `Write #`, `Input #`,
//! `Line Input #`, `Get`, `Put`, `Seek`, `Lock`, `Unlock`, `Width #`, `Name`.

use crate::constants::{Code, Constant};
use vb6_syntax::frontend::ast::{PrintItemKind, PrintSeparator};

use super::*;
use super::assign::{
    class_string_read, emit_class_string_read, join_leaves, join_parts,
    string_call, variable_slot,
};
use super::condition::{
    is_kept, keep, kept_string_operands, release, releasing, string_argument, StringOperand,
};
use super::decl::*;
use super::expr::*;
use super::variant_operators::{emit_computed_string, variant_field};

const INTEGER: u16 = 6;
const LONG: u16 = 8;

pub(super) fn lower_file_io(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let ExprNode::FileIoStmt { kind, channel, args, open_mode, open_flags, .. } = expr_arena.get(node_id) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    // Only `Close` and `Name` come without a channel; a `Print` without one is
    // the drawing method of a form or printer, not a file statement.
    let channel = *channel;
    let numbered = || channel.ok_or(LowerErrorKind::UnsupportedNode);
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

fn emit_tree(arena: &NodeArena, root: NodeRef) -> Code {
    let mut emitter = Emitter::new(arena);
    emitter.emit_expr(root, 1);
    emitter.into_code()
}

/// Whether the only argument of the call `node` is a `String`.
fn is_string_argument(module: &BoundModule, node: NodeId, expr_arena: &ExprArena) -> bool {
    let ExprNode::Call { args, .. } = expr_arena.get(node) else { return false };
    let ExprNode::ArgList { args } = expr_arena.get(*args) else { return false };
    matches!(args.as_slice(), [a] if module.types.get(&a.0) == Some(&VbaType::String))
}

/// A number operand before the statement's conversions.
enum Number {
    /// Already converted; nothing is kept for it.
    Ready(Code),
    /// A new string, or a class instance's, still to be kept and converted.
    Kept(StringOperand),
}

/// The first part of a number operand converted to `target`: what its own
/// parts need.
fn number_operand(
    ctx: &LowerCtx,
    node: NodeId,
    target: u16,
    expr_arena: &ExprArena,
) -> Result<Number, LowerErrorKind> {
    let node = unwrap_parens(node, expr_arena);
    let mut arena = NodeArena::new();
    if ctx.module.types.get(&node.0) == Some(&VbaType::String) && is_kept(ctx, node, expr_arena) {
        return Ok(Number::Kept(string_argument(ctx, node, expr_arena, &mut arena)?));
    }
    let root = lower_expr(ctx, node, expr_arena, &mut arena)?;
    let root = coerce_assign_value(ctx, node, root, target, &mut arena)?;
    Ok(Number::Ready(emit_tree(&arena, root)))
}

/// The second part: a kept string is put in its temporary and converted.
fn converted_number(
    ctx: &LowerCtx,
    node: NodeId,
    operand: Number,
    target: u16,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    match operand {
        Number::Ready(code) => Ok(code),
        Number::Kept(string) => {
            let mut arena = NodeArena::new();
            let value = keep(ctx, string, &mut arena);
            let node = unwrap_parens(node, expr_arena);
            let root = coerce_assign_value(ctx, node, value, target, &mut arena)?;
            Ok(emit_tree(&arena, root))
        }
    }
}

/// The number operands of a statement, each with the type it is converted to,
/// in the order written. Their parts are computed in that order; they are then
/// converted, and so kept, last first.
fn number_operands(
    ctx: &LowerCtx,
    operands: &[(NodeId, u16)],
    expr_arena: &ExprArena,
) -> Result<Vec<Code>, LowerErrorKind> {
    let computed = operands
        .iter()
        .map(|&(node, target)| number_operand(ctx, node, target, expr_arena))
        .collect::<Result<Vec<_>, _>>()?;
    let mut codes = operands
        .iter()
        .zip(computed)
        .rev()
        .map(|(&(node, target), operand)| converted_number(ctx, node, operand, target, expr_arena))
        .collect::<Result<Vec<_>, _>>()?;
    codes.reverse();
    Ok(codes)
}

fn append_all(codes: &[Code], out: &mut Code) {
    for code in codes {
        out.append(code);
    }
}

/// A string operand before the statement's conversions.
fn text_operand(
    ctx: &LowerCtx,
    node: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<StringOperand, LowerErrorKind> {
    let node = unwrap_parens(node, expr_arena);
    if fixed_length(ctx, node).is_some() {
        unimplemented!("copy a fixed-length string into a temporary for a file statement");
    }
    string_argument(ctx, node, expr_arena, arena)
}

/// Run `lower` for a statement, then release the strings its operands keep.
/// Refused where anything else it would have to release is made.
fn releasing_operands(
    ctx: &LowerCtx,
    out: &mut Code,
    lower: impl FnOnce(&mut Code) -> Result<(), LowerErrorKind>,
) -> Result<(), LowerErrorKind> {
    releasing(ctx, out, |out| {
        let owned_before = ctx.owned_temps_taken();
        let listed_before = ctx.listed_releases();
        lower(out)?;
        if ctx.owned_temps_taken() - owned_before != ctx.listed_releases() - listed_before {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        Ok(())
    })
}

/// The declared length of a fixed-length string variable.
pub(super) fn fixed_length(ctx: &LowerCtx, node: NodeId) -> Option<u16> {
    match ctx.module.resolutions.get(&node.0)? {
        NameResolution::Local { local_idx, .. } => ctx.proc.locals[*local_idx].fixed_string_len,
        resolution => ctx.module_variable(resolution)?.0.fixed_string_len,
    }
}

/// The declared type of the plain variable `node` names.
fn variable_type<'a>(ctx: &'a LowerCtx, node: NodeId, expr_arena: &ExprArena) -> Result<&'a VbaType, LowerErrorKind> {
    // Only a plain name is supported: an array element or a member needs its own
    // address computation, and any other expression a temporary copy.
    if ctx.module.resolutions.get(&node.0).is_some_and(|r| ctx.is_constant(r)) {
        unimplemented!("file statement operand that is a constant copy or a whole array");
    }
    if !ctx.is_variable_name(expr_arena, node) {
        unimplemented!("address of an array element, member or temporary copy of an expression");
    }
    match ctx.module.resolutions.get(&node.0).ok_or(LowerErrorKind::Unresolved)? {
        NameResolution::Local { local_idx, .. } => {
            let local = &ctx.proc.locals[*local_idx];
            if local.array_dims.is_some() {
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
        resolution => {
            let (var, _) =
                ctx.module_variable(resolution).ok_or(LowerErrorKind::UnsupportedNode)?;
            if var.array_dims.is_some() {
                unimplemented!("file statement operand that is a constant copy or a whole array");
            }
            Ok(&var.vba_type)
        }
    }
}

/// Push the address of the plain variable `node` names.
fn variable_address(ctx: &LowerCtx, node: NodeId, expr_arena: &ExprArena) -> Result<Code, LowerErrorKind> {
    variable_type(ctx, node, expr_arena)?;
    let mut out = Code::new();
    match ctx.module.resolutions.get(&node.0).ok_or(LowerErrorKind::Unresolved)? {
        NameResolution::Local { local_idx, .. } => {
            if ctx.proc.locals[*local_idx].is_static {
                emit_static_access(ctx, &mut out, &[0x06], ctx.static_offsets[*local_idx]);
            } else {
                out.push(0x04);
                out.extend_from_slice(&ctx.local_slot(*local_idx)?.frame_offset.to_le_bytes());
            }
        }
        NameResolution::Param { param_idx, .. } => {
            let slot = &ctx.param_slots[*param_idx];
            // A ByRef slot already holds the address.
            out.push(if slot.byref { 0x6c } else { 0x04 });
            out.extend_from_slice(&slot.frame_offset.to_le_bytes());
        }
        resolution => {
            let (slot, _) = variable_slot(ctx, resolution)?;
            slot.emit_address(ctx, &mut out);
        }
    }
    Ok(out)
}

/// Push a Long constant.
fn push_long(out: &mut Code, value: i32) {
    out.push(0xf5);
    out.extend_from_slice(&value.to_le_bytes());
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
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let &path = args.first().ok_or(LowerErrorKind::UnsupportedNode)?;
    let length = args.get(1).copied();
    releasing_operands(ctx, out, |out| {
        let mut arena = NodeArena::new();
        let text = text_operand(ctx, path, expr_arena, &mut arena)?;
        let number = number_operand(ctx, channel, INTEGER, expr_arena)?;
        let size = length
            .map(|length| number_operand(ctx, length, INTEGER, expr_arena))
            .transpose()?;
        // Converted in the order record length, channel, path.
        let size = match (length, size) {
            (Some(length), Some(size)) => {
                Some(converted_number(ctx, length, size, INTEGER, expr_arena)?)
            }
            _ => None,
        };
        let number = converted_number(ctx, channel, number, INTEGER, expr_arena)?;
        let text = keep(ctx, text, &mut arena);
        out.append(&emit_tree(&arena, text));
        out.append(&number);
        match size {
            Some(size) => out.extend(size),
            None => out.extend_from_slice(&[0xf4, 0xff]),
        }
        out.extend_from_slice(&[0xfe, 0x5d, operands[0], operands[1]]);
        Ok(())
    })
}

/// `Close`: with no channel every file is closed; otherwise the listed channels
/// are closed one by one, the last listed first.
fn lower_close(
    ctx: &LowerCtx,
    channels: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if channels.is_empty() {
        out.extend_from_slice(&[0xfd, 0x3e]);
        return Ok(());
    }
    releasing_operands(ctx, out, |out| {
        let operands: Vec<_> = channels.iter().map(|&channel| (channel, INTEGER)).collect();
        for number in number_operands(ctx, &operands, expr_arena)?.iter().rev() {
            out.append(number);
            out.extend_from_slice(&[0xfd, 0x3d]);
        }
        Ok(())
    })
}

/// `Name`: the old path, then the new one. The new path is converted, and so
/// kept and released, ahead of the old.
fn lower_rename(
    ctx: &LowerCtx,
    paths: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let &[old, new] = paths else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    releasing_operands(ctx, out, |out| {
        let mut arena = NodeArena::new();
        let old = text_operand(ctx, old, expr_arena, &mut arena)?;
        let new = text_operand(ctx, new, expr_arena, &mut arena)?;
        let new = keep(ctx, new, &mut arena);
        let old = keep(ctx, old, &mut arena);
        out.append(&emit_tree(&arena, old));
        out.append(&emit_tree(&arena, new));
        out.extend_from_slice(&[0xfb, 0xfb]);
        Ok(())
    })
}

/// `Seek`: the channel, then the position, which is converted first.
fn lower_seek(
    ctx: &LowerCtx,
    channel: NodeId,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let &[position] = args else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    releasing_operands(ctx, out, |out| {
        let operands = [(channel, INTEGER), (position, LONG)];
        append_all(&number_operands(ctx, &operands, expr_arena)?, out);
        out.extend_from_slice(&[0xfb, 0xfa]);
        Ok(())
    })
}

fn lower_lock(
    ctx: &LowerCtx,
    unlock: bool,
    channel: NodeId,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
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
    releasing_operands(ctx, out, |out| {
        let mut operands = vec![(channel, INTEGER)];
        operands.extend(first.map(|first| (first, LONG)));
        operands.extend(last.map(|last| (last, LONG)));
        let mut numbers = number_operands(ctx, &operands, expr_arena)?.into_iter();
        let mut push_next = |out: &mut Code| {
            if let Some(number) = numbers.next() {
                out.append(&number);
            }
        };
        push_next(out);
        for (written, default) in [(first, 1), (last, 0)] {
            match written {
                Some(_) => push_next(out),
                None => push_long(out, default),
            }
        }
        out.extend_from_slice(&[0xfe, 0x5e, flags, 0]);
        Ok(())
    })
}

fn lower_line_input(
    ctx: &LowerCtx,
    channel: NodeId,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let &[target] = args else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let read = match variable_type(ctx, target, expr_arena)? {
        VbaType::String if fixed_length(ctx, target).is_none() => 0xc0,
        VbaType::Variant => 0xbf,
        VbaType::String => unimplemented!("Line Input into a fixed-length string: read a temporary and copy it back"),
        _ => return Err(LowerErrorKind::UnsupportedType),
    };
    releasing_operands(ctx, out, |out| {
        append_all(&number_operands(ctx, &[(channel, INTEGER)], expr_arena)?, out);
        out.extend(variable_address(ctx, target, expr_arena)?);
        out.extend_from_slice(&[0xfc, read]);
        Ok(())
    })
}

/// The code of a type in an item list, and the bytes its value takes on the stack.
fn item_type(ty: &VbaType) -> Result<(u8, u16), LowerErrorKind> {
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
        _ => return Err(LowerErrorKind::UnsupportedType),
    })
}

/// Emit the statement opcode shared by the item-list statements: the list's
/// constant-table entry (a count and one code byte per item) and the number of
/// bytes to drop: the list's address, the channel and the values.
fn emit_item_list_op(op: [u8; 2], codes: &[u8], value_bytes: u16, out: &mut Code) {
    let mut list = (codes.len() as u16).to_le_bytes().to_vec();
    list.extend_from_slice(codes);
    out.extend_from_slice(&op);
    out.push_constant(Constant::ItemList(list));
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

fn output_item(ctx: &LowerCtx, index: usize, item: NodeId, expr_arena: &ExprArena) -> Result<OutputItem, LowerErrorKind> {
    let &ExprNode::PrintItem { kind, value, separator } = expr_arena.get(item) else {
        return Err(LowerErrorKind::UnsupportedNode);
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
            let ty = ctx.module.types.get(&value.0).ok_or(LowerErrorKind::UnsupportedType)?;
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
        (PrintItemKind::Spc, None) => return Err(LowerErrorKind::UnsupportedNode),
    }
    Ok(OutputItem { codes, value: pushed, position: kind != PrintItemKind::Value })
}

/// `Print #` / `Write #`: the values are pushed last first, then the channel.
/// A string made for the statement is kept in a temporary, taken in source
/// order, and released after the statement's operation.
fn lower_output(
    ctx: &LowerCtx,
    op: [u8; 2],
    channel: NodeId,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let items: Vec<OutputItem> = args
        .iter()
        .enumerate()
        .map(|(i, &item)| output_item(ctx, i, item, expr_arena))
        .collect::<Result<_, _>>()?;

    releasing(ctx, out, |out| {
        let owned_before = ctx.owned_temps_taken();
        let listed_before = ctx.listed_releases();
        let channel = lower_output_number(ctx, channel, expr_arena)?;
        let values = items
            .iter()
            .filter_map(|item| item.value.map(|(value, _)| (value, item.position)))
            .map(|(value, position)| {
                if position {
                    lower_output_number(ctx, value, expr_arena)
                } else {
                    lower_output_value(ctx, value, expr_arena)
                }
            })
            .collect::<Result<Vec<_>, _>>()?;
        // Releasing anything but these strings is not implemented.
        if ctx.owned_temps_taken() - owned_before != ctx.listed_releases() - listed_before {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        for value in values.iter().rev() {
            out.append(value);
        }
        out.append(&channel);

        let codes: Vec<u8> = items.iter().flat_map(|item| item.codes.iter().copied()).collect();
        let value_bytes = items.iter().filter_map(|item| item.value.map(|(_, bytes)| bytes)).sum();
        emit_item_list_op(op, &codes, value_bytes, out);
        Ok(())
    })
}

/// The channel, or a column of `Spc`/`Tab`: a number converted to `Integer`.
fn lower_output_number(
    ctx: &LowerCtx,
    node: NodeId,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let node = unwrap_parens(node, expr_arena);
    let kept = is_kept(ctx, node, expr_arena);
    refuse_unkept(ctx, node, kept, expr_arena);
    let mut arena = NodeArena::new();
    let root = match kept_string_operands(ctx, [node], expr_arena, &mut arena)? {
        Some([root]) => root,
        None => lower_expr(ctx, node, expr_arena, &mut arena)?,
    };
    let root = coerce_assign_value(ctx, node, root, INTEGER, &mut arena)?;
    Ok(emit_tree(&arena, root))
}

/// A value written by the statement, in its own type.
fn lower_output_value(
    ctx: &LowerCtx,
    node: NodeId,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let mut out = Code::new();
    if let Some(read) = class_string_read(ctx, node, expr_arena) {
        let temp = emit_class_string_read(ctx, read, &mut out)?;
        release(ctx, vec![temp]);
        return Ok(out);
    }
    if is_kept(ctx, node, expr_arena) {
        release(ctx, emit_computed_string(ctx, node, expr_arena, &mut out)?);
        release(ctx, vec![alloc_concat_temp(ctx, &mut out)]);
        return Ok(out);
    }
    match ctx.module.types.get(&node.0) {
        Some(VbaType::Variant) => {
            refuse_unkept(ctx, node, false, expr_arena);
            if let Some(slot) = variant_field(ctx, node, expr_arena) {
                slot.emit_address(ctx, &mut out);
                return Ok(out);
            }
            variable_address(ctx, node, expr_arena)
        }
        Some(VbaType::String) => {
            if fixed_length(ctx, node).is_some() {
                unimplemented!("copy a fixed-length string into a temporary for a file statement");
            }
            if join_parts(ctx, node, expr_arena).is_some() {
                let operands = join_leaves(ctx, node, expr_arena);
                // A join with a class's string is not implemented here.
                if operands.iter().any(|&op| class_string_read(ctx, op, expr_arena).is_some()) {
                    return Err(LowerErrorKind::UnsupportedNode);
                }
                unimplemented!("join with a Variant or object operand as a file statement string");
            }
            lower_output_plain(ctx, node, expr_arena)
        }
        _ => lower_output_plain(ctx, node, expr_arena),
    }
}

/// A value that is not itself kept in a temporary.
fn lower_output_plain(
    ctx: &LowerCtx,
    node: NodeId,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    refuse_unkept(ctx, node, false, expr_arena);
    // A property read through a class instance is a call with its own temporaries.
    if let ExprNode::MemberAccess { base, .. } = expr_arena.get(node) {
        if member_access_base_is_class(ctx.module, *base) {
            unimplemented!("file statement value: property read with its temporaries");
        }
    }
    let mut arena = NodeArena::new();
    let root = lower_expr(ctx, node, expr_arena, &mut arena)?;
    Ok(emit_tree(&arena, root))
}

/// Refuse a value whose evaluation makes a temporary that nothing here would
/// keep and release. `kept` says whether what takes `node` does that for a
/// string: a join, a comparison, `Len`, or the statement for its own value.
fn refuse_unkept(ctx: &LowerCtx, node: NodeId, kept: bool, expr_arena: &ExprArena) {
    let builtin = ctx.module.builtins.get(&node.0);
    let (name, args) = match *expr_arena.get(node) {
        ExprNode::Call { func, args } => (Some(func), Some(args)),
        ExprNode::NameRef { .. } | ExprNode::MemberAccess { .. } => (Some(node), None),
        _ => (None, None),
    };
    let procedure = name.is_some_and(|name| names_procedure(ctx.module.resolutions.get(&name.0)));
    if procedure && matches!(ctx.module.types.get(&node.0), Some(VbaType::Variant) | None) {
        unimplemented!("file statement value: keep a procedure's Variant result in a temporary");
    }
    let join = matches!(expr_arena.get(node), ExprNode::BinOp { op: BinOpKind::Cat, .. });
    let made = matches!(builtin, Some(BuiltinCall::RuntimeVariant { .. }))
        || join
        || (matches!(builtin, Some(BuiltinCall::Convert(VbaType::String)))
            && !is_string_argument(ctx.module, node, expr_arena))
        || string_call(ctx, node, expr_arena).is_some()
        || class_string_read(ctx, node, expr_arena).is_some();
    // Only a join, a converted number, a procedure's `String` or a class's
    // string is kept by what takes it.
    if made && !(kept && is_kept(ctx, node, expr_arena)) {
        unimplemented!("file statement value: keep a call's string or Variant result in a temporary");
    }
    let keeps = match expr_arena.get(node) {
        // Parentheses and argument lists only pass their value on.
        ExprNode::Paren { .. } | ExprNode::ArgList { .. } => kept,
        ExprNode::BinOp { op, .. } => join || is_comparison_op(*op),
        _ => matches!(builtin, Some(BuiltinCall::Unary(UnaryIntrinsic::Len))),
    };
    // A procedure's name is not a value of its own.
    if procedure {
        if let Some(args) = args {
            refuse_unkept(ctx, args, false, expr_arena);
        }
        return;
    }
    expr_arena
        .get(node)
        .for_each_child(&mut |child| refuse_unkept(ctx, child, keeps, expr_arena));
}

/// `Input #`: the variables' addresses are pushed last first, then the channel.
fn lower_input(
    ctx: &LowerCtx,
    channel: NodeId,
    targets: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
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
    releasing_operands(ctx, out, |out| {
        let listed_before = (ctx.listed_releases(), ctx.listed_locks());
        append_all(&number_operands(ctx, &[(channel, INTEGER)], expr_arena)?, out);
        // Where what the channel keeps is released among the items is not known.
        if (ctx.listed_releases(), ctx.listed_locks()) != listed_before {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        emit_item_list_op([0xff, 0x10], &codes, 4 * targets.len() as u16, out);
        Ok(())
    })
}

/// `Get` / `Put`: channel, record number if written, the variable's address and
/// its length (0 a variable-length string, -1 a Variant).
fn lower_record_io(
    ctx: &LowerCtx,
    put: bool,
    channel: NodeId,
    args: &[NodeId],
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    let (record, variable) = match *args {
        [variable] => (None, variable),
        [record, variable] => (Some(record), variable),
        _ => return Err(LowerErrorKind::UnsupportedNode),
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
        _ => return Err(LowerErrorKind::UnsupportedType),
    };
    releasing_operands(ctx, out, |out| {
        let mut operands = vec![(channel, INTEGER)];
        operands.extend(record.map(|record| (record, LONG)));
        append_all(&number_operands(ctx, &operands, expr_arena)?, out);
        out.extend(variable_address(ctx, variable, expr_arena)?);
        push_long(out, length);
        let with_record = u8::from(record.is_some());
        if fixed.is_some() {
            out.extend_from_slice(&[0xff, if put { 0x14 } else { 0x12 } + with_record]);
        } else {
            out.extend_from_slice(&[0xfc, if put { 0x77 } else { 0x75 } + with_record]);
        }
        Ok(())
    })
}
