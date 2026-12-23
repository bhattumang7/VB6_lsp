//! Operators whose result is a `Variant`: arithmetic, logical, comparison,
//! pattern and join operators with a `Variant` operand, and the join of a
//! `Boolean` or a date with a `String`. The other operands are converted into
//! `Variant`s and every operator leaves its result in a temporary. A result
//! that owns a string is released after the statement, in the order in which
//! the results are used.

use super::arguments::Conversion;
use super::condition::release;
use vb6_sema::sema::operator_types;

use super::assign::{emit_variant_copy, emit_variant_move, variable_slot, AssignSite, Slot};
use super::expr::resolve_udt_field;
use super::coerce::conversion_tag;
use super::assign::{
    class_string_read, emit_class_string_read, emit_concat_operands, emit_string_call, join_leaves,
    join_parts, string_call,
};
use super::decl::alloc_concat_temp;
use super::stmt::lower_expr_to_bytes;
use super::stmt::{lower_converted, lower_expr_to_bytes_coerced};
use super::decl::emit_variant_temp_free;
use super::intrinsics::{
    emit_object_temp_release_list, emit_runtime_string_call, emit_temp_release_list, lower_call,
};
use super::result::ResultKind;
use super::condition::{release_all, releasing_after_move};
use super::element::{
    is_array_element, lower_element_reference, lower_variant_element_operand,
};
use super::file_io::fixed_length;
use super::decl::{member_access_base_is_class, single_index};
use super::expr::{lower_expr, unparenthesized};
use super::project::names_procedure;
use super::*;

/// The node of a `Variant` constant.
const VARIANT_CONSTANT: u16 = 5;
/// The node holding instructions already made.
const BYTES: u16 = 0x7e;
/// The node naming a temporary's frame offset.
const TEMPORARY: u16 = 4;
/// The node of a conversion.
const CONVERSION: u16 = 0x78;
/// The node testing a value for being true, and the flags selecting the
/// instruction that tests a `Variant`.
const TRUTH_TEST: u16 = 0xe;
const TRUTH_OF_VARIANT: u32 = 0x700;
/// The use of a value passed to a procedure.
const ARGUMENT: u32 = 3;
/// The node of `^`.
const POWER: u16 = 0x1a;
pub(super) const VARIANT: u16 = 15;
const STRING: u16 = 16;
/// Marks a conversion whose `Variant` operand is a temporary.
const FROM_TEMPORARY: u32 = 0x200;
/// Marks a constant compared with a `Variant` as keeping its own type.
const TYPED_CONSTANT: u32 = 0x4000;
/// Marks a converted value compared with a `Variant` as keeping its own type.
const TYPED_CONVERSION: u32 = 0x8000;

/// An operator's result or one of its operands.
struct Value {
    node: NodeRef,
    /// The temporary to release once the value has been used.
    owned: Option<i16>,
    /// The temporaries of a computed string the value was made from.
    strings: Vec<i16>,
}

/// The expression inside any parentheses around an operator or a constant.
fn without_grouping(id: NodeId, expr_arena: &ExprArena) -> NodeId {
    let mut inner = id;
    while let ExprNode::Paren { inner: next } = expr_arena.get(inner) {
        inner = *next;
    }
    if matches!(expr_arena.get(inner), ExprNode::BinOp { .. } | ExprNode::Literal { .. }) {
        inner
    } else {
        id
    }
}

/// The type the value of `id` has as an operand. Only operators differ from
/// the expression's recorded type.
fn operand_type(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<VbaType> {
    match expr_arena.get(without_grouping(id, expr_arena)) {
        ExprNode::BinOp { op, lhs, rhs } if *op != BinOpKind::Is => {
            let left = operand_type(ctx, *lhs, expr_arena)?;
            let right = operand_type(ctx, *rhs, expr_arena)?;
            Some(operator_types(*op, &left, &right)?.result)
        }
        _ if variant_unary(ctx, id, expr_arena).is_some()
            || variant_instr(ctx, id, expr_arena).is_some() =>
        {
            Some(VbaType::Variant)
        }
        _ => ctx.module.types.get(&id.0).cloned(),
    }
}

/// The instruction and argument of `Len`, `Abs`, `Int` or `Fix` of a
/// `Variant`, which is an operator with one operand and a `Variant` result.
fn variant_unary(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<(u16, NodeId)> {
    let id = without_grouping(id, expr_arena);
    let (Some(BuiltinCall::Unary(function)), ExprNode::Call { args, .. }) =
        (ctx.module.builtins.get(&id.0), expr_arena.get(id))
    else {
        return None;
    };
    let opcode = match function {
        UnaryIntrinsic::Abs => 8,
        UnaryIntrinsic::Int => 9,
        UnaryIntrinsic::Fix => 0xa,
        UnaryIntrinsic::Len => 0xc,
        UnaryIntrinsic::Sgn => return None,
    };
    let arg = without_grouping(single_index(*args, expr_arena)?, expr_arena);
    // The function of a constant is computed now, which is not implemented.
    let constant = matches!(expr_arena.get(arg), ExprNode::Literal { .. })
        || is_constant_name(ctx, arg);
    (!constant && operand_type(ctx, arg, expr_arena) == Some(VbaType::Variant))
        .then_some((opcode, arg))
}

/// Whether `id` has a `Variant` value, which a comparison of `Variant`s has too.
pub(super) fn is_variant_value(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    operand_type(ctx, id, expr_arena) == Some(VbaType::Variant)
}

fn is_variant_operator(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    matches!(expr_arena.get(without_grouping(id, expr_arena)), ExprNode::BinOp { op, .. } if *op != BinOpKind::Is)
        && operand_type(ctx, id, expr_arena) == Some(VbaType::Variant)
}

/// The start and the two strings of an `InStr` that searches a `Variant` or
/// searches for one. Both strings are then taken as `Variant`s and the result
/// is a `Variant`.
fn variant_instr(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Option<(Option<NodeId>, NodeId, NodeId)> {
    let id = without_grouping(id, expr_arena);
    let (Some(BuiltinCall::Instr { .. }), ExprNode::Call { args, .. }) =
        (ctx.module.builtins.get(&id.0), expr_arena.get(id))
    else {
        return None;
    };
    let ExprNode::ArgList { args } = expr_arena.get(*args) else {
        return None;
    };
    let (start, first, second) = match args[..] {
        [first, second] => (None, first, second),
        [start, first, second] => (Some(start), first, second),
        _ => return None,
    };
    let [first, second] = [first, second].map(|arg| without_grouping(arg, expr_arena));
    [first, second]
        .iter()
        .any(|&arg| operand_type(ctx, arg, expr_arena) == Some(VbaType::Variant))
        .then_some((start, first, second))
}

/// The `InStr` of `Variant`s. What the strings need is taken first, then the
/// `Variant`s made of them, the second string's ahead of the first's, then
/// what the start needs and last the result, which is released as an operand
/// is.
fn lower_variant_instr(
    ctx: &LowerCtx,
    (start, first, second): (Option<NodeId>, NodeId, NodeId),
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    releases: &mut Releases,
) -> Result<Value, LowerErrorKind> {
    let first = evaluate_side(ctx, first, expr_arena, arena, releases)?;
    let second = evaluate_side(ctx, second, expr_arena, arena, releases)?;
    let second = as_variant(ctx, second, false, expr_arena, arena)?;
    let first = as_variant(ctx, first, false, expr_arena, arena)?;
    releases.variants.extend(second.owned);
    releases.variants.extend(first.owned);
    let mut code = Code::new();
    match start {
        // A start that needs a temporary of its own is not implemented.
        Some(start) if is_computed_value(ctx, start, expr_arena) => {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        Some(start) => {
            code.append(&lower_expr_to_bytes_coerced(ctx, start, expr_arena, Some(8))?)
        }
        None => code.extend_from_slice(&[0xf5, 0x01, 0x00, 0x00, 0x00]),
    }
    for operand in [first.node, second.node] {
        let mut emitter = Emitter::new(arena);
        emitter.emit_expr(operand, 2);
        code.append(&emitter.into_code());
    }
    // The omitted compare argument follows `Option Compare`.
    code.push(0xf5);
    code.extend_from_slice(&(ctx.module.option_compare as i32).to_le_bytes());
    let temp = ctx.take_temp(10, true);
    code.extend_from_slice(&[0xfe, 0xfe]);
    code.extend_from_slice(&temp.to_le_bytes());
    let offset = arena.alloc_code(&code);
    let node = arena.alloc(NodeArena::node(BYTES, VARIANT, offset, code.len() as u32, 0, 0));
    Ok(Value { node, owned: Some(temp), strings: Vec::new() })
}

/// The callee and arguments of a call of a function returning a `Variant`.
fn variant_call(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<(NodeId, NodeId)> {
    let id = without_grouping(id, expr_arena);
    // A name written without parentheses is a call too, with no arguments.
    let (func, args) = match expr_arena.get(id) {
        ExprNode::Call { func, args } => (*func, *args),
        ExprNode::NameRef { .. } | ExprNode::MemberAccess { .. } => (id, id),
        _ => return None,
    };
    if ctx.module.builtins.contains_key(&id.0) {
        return None;
    }
    let (proc, _) = ctx.procedure(ctx.module.resolutions.get(&func.0)?)?;
    matches!(ResultKind::of(ctx.module, proc), Ok(Some(ResultKind::Variant)))
        .then_some((func, args))
}

/// Whether `id` is a `Variant` left in a temporary by the statement: an
/// operator's result or a function's.
pub(super) fn is_computed_variant(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    is_variant_operator(ctx, id, expr_arena)
        || variant_unary(ctx, id, expr_arena).is_some()
        || variant_instr(ctx, id, expr_arena).is_some()
        || variant_call(ctx, id, expr_arena).is_some()
        || runtime_variant_call(ctx, id, expr_arena).is_some()
}

/// The call of a runtime function whose result is a `Variant`.
fn runtime_variant_call(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<NodeId> {
    let id = without_grouping(id, expr_arena);
    matches!(ctx.module.builtins.get(&id.0), Some(BuiltinCall::RuntimeVariant { .. })).then_some(id)
}

/// Evaluate an operator or a function call, for which `is_computed_variant`
/// holds.
fn lower_computed_variant(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    releases: &mut Releases,
) -> Result<Value, LowerErrorKind> {
    if let Some(call) = runtime_variant_call(ctx, id, expr_arena) {
        let mut code = Code::new();
        let (temp, free) = emit_runtime_string_call(ctx, call, expr_arena, &mut code)?;
        // A second temporary of the call is released ahead of the result.
        releases.variants.extend(free.into_iter().filter(|&t| t != temp));
        Slot::Frame(temp).emit_address(ctx, &mut code);
        let offset = arena.alloc_code(&code);
        let node = arena.alloc(NodeArena::node(BYTES, VARIANT, offset, code.len() as u32, 0, 0));
        return Ok(Value { node, owned: Some(temp), strings: Vec::new() });
    }
    if let Some(search) = variant_instr(ctx, id, expr_arena) {
        return lower_variant_instr(ctx, search, expr_arena, arena, releases);
    }
    if let Some((opcode, arg)) = variant_unary(ctx, id, expr_arena) {
        let operand = match evaluate_side(ctx, arg, expr_arena, arena, releases)? {
            Operand::Ready(value) => value,
            _ => return Err(LowerErrorKind::UnsupportedNode),
        };
        releases.variants.extend(operand.owned);
        let temp = temporary(ctx.take_temp(10, true), arena);
        let node = NodeArena::node(opcode, VARIANT, operand.node.0, 0, temp.0, 0);
        return Ok(Value { node: arena.alloc(node), owned: None, strings: Vec::new() });
    }
    let Some((func, args)) = variant_call(ctx, id, expr_arena) else {
        let id = without_grouping(id, expr_arena);
        return lower_operator(ctx, id, expr_arena, arena, releases);
    };
    let mut code = Code::new();
    let temp = lower_call(ctx, func, args, true, expr_arena, &mut code)?
        .ok_or(LowerErrorKind::UnsupportedNode)?;
    Slot::Frame(temp).emit_address(ctx, &mut code);
    let offset = arena.alloc_code(&code);
    let node = arena.alloc(NodeArena::node(BYTES, VARIANT, offset, code.len() as u32, 0, 0));
    Ok(Value { node, owned: Some(temp), strings: Vec::new() })
}

/// `x = <Variant operator or function call>` with a variable `x`.
pub(super) fn assign_variant_operator(
    site: &AssignSite,
    out: &mut Code,
) -> Result<bool, LowerErrorKind> {
    let (ctx, expr_arena) = (site.ctx, site.expr_arena);
    if !is_computed_variant(ctx, site.value_id, expr_arena) {
        return Ok(false);
    }
    let (target, ty) = site.variable()?;
    // The target's type tag and store context; a `Variant` takes the result
    // as it is.
    let conversion = match ty {
        VbaType::Variant => None,
        VbaType::Object => return Err(LowerErrorKind::UnsupportedType),
        _ => {
            let tag = conversion_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?;
            // A new string is moved into the target.
            let store = if *ty == VbaType::String {
                9
            } else {
                load_store_ctx(ty).ok_or(LowerErrorKind::UnsupportedType)?
            };
            Some((tag, store))
        }
    };

    let mut arena = NodeArena::new();
    let mut releases = Releases::default();
    let value = lower_computed_variant(ctx, site.value_id, expr_arena, &mut arena, &mut releases)?;
    match conversion {
        None => {
            let mut emitter = Emitter::new(&arena);
            emitter.emit_expr(value.node, 2);
            out.append(&emitter.into_code());
            emit_variant_move(ctx, target, out);
        }
        Some((tag, store)) => {
            releases.variants.extend(value.owned);
            let mut node = NodeArena::node(CONVERSION, tag, value.node.0, u32::from(VARIANT), 0, 0);
            if tag == STRING {
                node.w[1] = FROM_TEMPORARY;
            }
            let node = arena.alloc(node);
            let mut emitter = Emitter::new(&arena);
            let on_fpu = emitter.emit_expr(node, 2) != 0;
            target.store_with(ctx, store, on_fpu, &mut emitter);
            out.append(&emitter.into_code());
        }
    }
    releases.emit(out);
    Ok(true)
}

/// `x = <number>` with a `Variant` `x`: the number is made into a `Variant` in
/// a temporary, which is moved into the target. Returns `false`, with nothing
/// written, for a value that is not a number.
pub(super) fn assign_number_to_variant(
    site: &AssignSite,
    target: Slot,
    out: &mut Code,
) -> Result<bool, LowerErrorKind> {
    let (ctx, expr_arena) = (site.ctx, site.expr_arena);
    let id = unparenthesized(site.value_id, expr_arena);
    let number = match expr_arena.get(id) {
        ExprNode::Literal { lit } => !matches!(lit, AstLit::Str(_)),
        _ if is_constant_name(ctx, id) || is_variable(ctx, id, expr_arena) => {
            is_numeric(operand_type(ctx, id, expr_arena))
        }
        _ => is_number_value(ctx, id, expr_arena),
    };
    if !number {
        return Ok(false);
    }
    let mut arena = NodeArena::new();
    let value = lower_operand(ctx, id, expr_arena, &mut arena)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(value.node, 2);
    out.append(&emitter.into_code());
    emit_variant_move(ctx, target, out);
    Ok(true)
}

/// The temporaries a statement releases when it is done, each list in the order
/// its values are used: the strings ahead of the `Variant`s.
#[derive(Default)]
pub(super) struct Releases {
    pub(super) strings: Vec<i16>,
    /// The object references, released after the strings.
    pub(super) objects: Vec<i16>,
    pub(super) variants: Vec<i16>,
    /// The array locks to undo, after everything else.
    pub(super) locks: Vec<i16>,
}

impl Releases {
    pub(super) fn emit(&self, out: &mut Code) {
        emit_temp_release_list(&self.strings, out);
        emit_object_temp_release_list(&self.objects, out);
        if !self.variants.is_empty() {
            emit_variant_temp_free(out, &self.variants);
        }
        for &lock in &self.locks {
            let arena = NodeArena::new();
            let mut emitter = Emitter::new(&arena);
            emitter.emit_opcode_with_operand(super::element::UNLOCK_ARRAY, lock as u16);
            out.append(&emitter.into_code());
        }
    }
}

/// How a `String` or `Variant` value gets into the storage it is assigned to.
pub(super) enum Transfer {
    /// The value is a constant's, a variable's or an element's, which keeps it.
    Copy,
    /// The value was computed. The temporaries listed own strings the value
    /// refers to, and are released by a statement that does not hand them on
    /// to a variable.
    Move(Vec<i16>),
}

/// A value to be assigned into a `Variant`.
pub(super) struct AssignedValue {
    pub(super) node: NodeRef,
    pub(super) transfer: Transfer,
    /// The temporaries of computed strings the value was made from, released
    /// by every statement, ahead of any other.
    pub(super) strings: Vec<i16>,
}

/// The `Variant` element `id`, loaded as an assigned value is.
pub(super) fn lower_variant_element_value(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let ExprNode::Call { func, args } = expr_arena.get(unparenthesized(id, expr_arena)) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    lower_element_reference(ctx, *func, *args, expr_arena, arena, false)?
        .ok_or(LowerErrorKind::UnsupportedNode)
}

/// The truth of the `Variant` condition `id`. A comparison other than `Like`
/// gives a `Boolean` itself; any other value is tested for being true.
pub(super) fn lower_variant_truth(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    releases: &mut Releases,
) -> Result<NodeRef, LowerErrorKind> {
    let id = without_grouping(id, expr_arena);
    let boolean = conversion_tag(&VbaType::Boolean).ok_or(LowerErrorKind::UnsupportedType)?;
    if matches!(expr_arena.get(id), ExprNode::BinOp { op, .. }
        if is_comparison_op(*op) && !matches!(op, BinOpKind::Like | BinOpKind::Is))
    {
        let OperatorParts { opcode, left, right } =
            lower_operator_parts(ctx, id, expr_arena, arena, releases)?;
        let mut node = NodeArena::node(opcode, boolean, left.0, right.0, 0, 0);
        if ctx.compares_text() {
            node = NodeArena::text_comparison(node);
        }
        return Ok(arena.alloc(node));
    }
    let value = if is_computed_variant(ctx, id, expr_arena) {
        lower_computed_variant(ctx, id, expr_arena, arena, releases)?
    } else if cvar_operand(ctx, id, expr_arena).is_some() {
        match evaluate_side(ctx, id, expr_arena, arena, releases)? {
            Operand::Ready(value) => value,
            _ => return Err(LowerErrorKind::UnsupportedNode),
        }
    } else {
        match evaluate_operand(ctx, id, expr_arena, arena)? {
            Operand::Ready(value) => value,
            _ => return Err(LowerErrorKind::UnsupportedNode),
        }
    };
    releases.variants.extend(value.owned);
    let mut node = NodeArena::node(TRUTH_TEST, boolean, value.node.0, 0, 0, 0);
    node.w[1] |= TRUTH_OF_VARIANT;
    Ok(arena.alloc(node))
}

/// The value of `id` made into a `Variant` to be assigned, or `None` for a
/// value of a shape handled elsewhere or not at all.
pub(super) fn lower_string_or_variant_value(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<Option<AssignedValue>, LowerErrorKind> {
    let id = without_grouping(id, expr_arena);
    let ty = operand_type(ctx, id, expr_arena);
    if is_computed_variant(ctx, id, expr_arena) {
        let mut releases = Releases::default();
        let value = lower_computed_variant(ctx, id, expr_arena, arena, &mut releases)?;
        releases.variants.extend(value.owned);
        return Ok(Some(AssignedValue {
            node: value.node,
            transfer: Transfer::Move(releases.variants),
            strings: releases.strings,
        }));
    }
    let join = is_simple_join(ctx, id, expr_arena);
    let simple = is_simple(ctx, id, expr_arena) && fixed_length(ctx, id).is_none();
    let number = !matches!(ty, Some(VbaType::String | VbaType::Variant))
        && (simple || is_number_value(ctx, id, expr_arena));
    let text = matches!(ty, Some(VbaType::String | VbaType::Variant)) && simple;
    // `Empty` and `Null` are not made here.
    let empty = matches!(
        expr_arena.get(unparenthesized(id, expr_arena)),
        ExprNode::Literal { lit: AstLit::Empty | AstLit::Null }
    );
    // What a comparison of strings makes is released by the statement.
    if empty || !(join || number || text || is_string_comparison(ctx, id, expr_arena)) {
        return Ok(None);
    }
    if ty == Some(VbaType::Variant) && is_array_element(ctx, id, expr_arena) {
        let node = lower_variant_element_value(ctx, id, expr_arena, arena)?;
        let transfer = Transfer::Copy;
        return Ok(Some(AssignedValue { node, transfer, strings: Vec::new() }));
    }
    let id = unparenthesized(id, expr_arena);
    let value = if is_string_comparison(ctx, id, expr_arena) {
        let comparison = Operand::Typed {
            id,
            value: lower_expr(ctx, id, expr_arena, arena)?,
            ty: VbaType::Boolean,
            variable: false,
            strings: Vec::new(),
        };
        as_variant(ctx, comparison, false, expr_arena, arena)?
    } else {
        lower_operand(ctx, id, expr_arena, arena)?
    };
    let transfer = if text {
        Transfer::Copy
    } else {
        Transfer::Move(value.owned.into_iter().collect())
    };
    Ok(Some(AssignedValue { node: value.node, transfer, strings: value.strings }))
}

pub(super) fn is_string_comparison(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let string = |id: NodeId| ctx.module.types.get(&id.0) == Some(&VbaType::String);
    matches!(
        expr_arena.get(unparenthesized(id, expr_arena)),
        ExprNode::BinOp { op, lhs, rhs } if is_comparison_op(*op) && string(*lhs) && string(*rhs)
    )
}

/// The operand that pushes a `String` by running `code`.
pub(super) fn string_bytes(code: &Code, arena: &mut NodeArena) -> NodeRef {
    let offset = arena.alloc_code(code);
    arena.alloc(NodeArena::node(BYTES, STRING, offset, code.len() as u32, 0, 0))
}

fn temporary(offset: i16, arena: &mut NodeArena) -> NodeRef {
    arena.alloc(NodeArena::node(TEMPORARY, 0, u32::from(offset as u16), 0, 0, 0))
}

/// An operator with a `Variant` result. The temporaries are taken in this
/// order: those the left operand needs to be evaluated, those the right one
/// needs, those of the two conversions to `Variant`, then the result's.
fn lower_operator(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    releases: &mut Releases,
) -> Result<Value, LowerErrorKind> {
    let ExprNode::BinOp { op, .. } = expr_arena.get(id) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let op = *op;
    let comparison = is_comparison_op(op);
    let OperatorParts { opcode, left, right } =
        lower_operator_parts(ctx, id, expr_arena, arena, releases)?;

    let offset = ctx.take_temp(10, true);
    let temp = temporary(offset, arena);
    let mut node = NodeArena::node(opcode, VARIANT, left.0, right.0, temp.0, 0);
    if comparison && ctx.compares_text() {
        node = NodeArena::text_comparison(node);
    }
    // Only sums and joins can make a string.
    let owned = matches!(op, BinOpKind::Add | BinOpKind::Cat).then_some(offset);
    Ok(Value { node: arena.alloc(node), owned, strings: Vec::new() })
}

/// The instruction of a `Variant` operator and its two operands.
struct OperatorParts {
    opcode: u16,
    left: NodeRef,
    right: NodeRef,
}

/// Evaluate both operands of the `Variant` operator `id`.
fn lower_operator_parts(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    releases: &mut Releases,
) -> Result<OperatorParts, LowerErrorKind> {
    let ExprNode::BinOp { op, lhs, rhs } = expr_arena.get(id) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let op = *op;
    let (lhs, rhs) = (without_grouping(*lhs, expr_arena), without_grouping(*rhs, expr_arena));
    let left_type = operand_type(ctx, lhs, expr_arena).ok_or(LowerErrorKind::Unresolved)?;
    let right_type = operand_type(ctx, rhs, expr_arena).ok_or(LowerErrorKind::Unresolved)?;
    let types =
        operator_types(op, &left_type, &right_type).ok_or(LowerErrorKind::UnsupportedType)?;
    let comparison = is_comparison_op(op);
    // Every operand of such an operator is taken as a `Variant`; only a
    // comparison or a pattern match of other types has another kind of result.
    if types.left != VbaType::Variant
        || types.right != VbaType::Variant
        || types.swapped
        || types.concatenates
    {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let opcode = match op {
        BinOpKind::Pow => POWER,
        _ => binop_node_opcode(op).ok_or(LowerErrorKind::UnsupportedNode)?,
    };

    let left = evaluate_side(ctx, lhs, expr_arena, arena, releases)?;
    let right = evaluate_side(ctx, rhs, expr_arena, arena, releases)?;
    let left = as_variant(ctx, left, comparison, expr_arena, arena)?;
    let right = as_variant(ctx, right, comparison, expr_arena, arena)?;
    releases.variants.extend(left.owned);
    releases.variants.extend(right.owned);
    Ok(OperatorParts { opcode, left: left.node, right: right.node })

}

fn is_numeric(ty: Option<VbaType>) -> bool {
    matches!(
        ty,
        Some(
            VbaType::Boolean
                | VbaType::Byte
                | VbaType::Integer
                | VbaType::Long
                | VbaType::Single
                | VbaType::Double
                | VbaType::Currency
                | VbaType::Date
        )
    )
}

/// Whether `id` names a variable, not a constant or a procedure.
pub(super) fn is_variable(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    ctx.is_variable_name(expr_arena, id) && !names_procedure(ctx.module.resolutions.get(&id.0))
}

/// The place of the `Variant` field of a record that `id` names, if it names
/// one. Such a field is used as a `Variant` variable is.
pub(super) fn variant_field(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<Slot> {
    let ExprNode::MemberAccess { base, member, bang: false, .. } = *expr_arena.get(id) else {
        return None;
    };
    if ctx.names_module_variable(id)
        || member_access_base_is_class(ctx.module, base)
        || ctx.module.types.get(&id.0) != Some(&VbaType::Variant)
    {
        return None;
    }
    resolve_udt_field(ctx, id, base, member).ok().map(|field| field.slot)
}

/// The address of the `Variant` variable or record field `id` names, a
/// `Static` variable included.
pub(super) fn variant_address(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    match variant_field(ctx, id, expr_arena) {
        Some(slot) => Ok(variant_variable(ctx, slot, arena)),
        None => lower_expr(ctx, id, expr_arena, arena),
    }
}

pub(super) fn is_constant_name(ctx: &LowerCtx, id: NodeId) -> bool {
    ctx.is_constant_node(id)
}

/// A constant or a variable: taken as it stands, with nothing made on the way.
fn is_simple(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let id = unparenthesized(id, expr_arena);
    matches!(expr_arena.get(id), ExprNode::Literal { .. })
        || is_array_element(ctx, id, expr_arena)
        || is_constant_name(ctx, id)
        || is_variable(ctx, id, expr_arena)
        || variant_field(ctx, id, expr_arena).is_some()
}

/// Whether `id` is a number whose value is complete once computed: nothing it
/// makes on the way has to be released.
fn is_number_value(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let id = unparenthesized(id, expr_arena);
    if !is_numeric(operand_type(ctx, id, expr_arena)) {
        return false;
    }
    // A part of an operator or argument of a conversion: a number as above, or
    // a constant or variable of any type but an object.
    let part = |id: NodeId| {
        is_number_value(ctx, id, expr_arena)
            || (is_simple(ctx, id, expr_arena)
                && operand_type(ctx, id, expr_arena) != Some(VbaType::Object))
    };
    if is_simple(ctx, id, expr_arena) || names_procedure(ctx.module.resolutions.get(&id.0)) {
        return true;
    }
    match expr_arena.get(id) {
        ExprNode::BinOp { op, lhs, rhs } if *op != BinOpKind::Is => part(*lhs) && part(*rhs),
        ExprNode::UnOp { operand, .. } => part(*operand),
        ExprNode::MemberAccess { base, .. } => {
            !member_access_base_is_class(ctx.module, *base)
        }
        ExprNode::Call { func, args } => match ctx.module.builtins.get(&id.0) {
            None => {
                names_procedure(ctx.module.resolutions.get(&func.0))
                    || super::bounds::bound_function(ctx, *func, expr_arena).is_some()
            }
            Some(BuiltinCall::Convert(_)) => single_index(*args, expr_arena).is_some_and(part),
            // `Len`, `Abs` and the like of a constant are not implemented.
            Some(BuiltinCall::Unary(_)) => single_index(*args, expr_arena)
                .is_some_and(|arg| uses_variable(ctx, arg, expr_arena) && part(arg)),
            Some(_) => false,
        },
        _ => false,
    }
}

/// Whether `id` reads a variable, so is not a constant.
fn uses_variable(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let id = unparenthesized(id, expr_arena);
    is_variable(ctx, id, expr_arena)
        || is_array_element(ctx, id, expr_arena)
        || variant_field(ctx, id, expr_arena).is_some()
        || match expr_arena.get(id) {
            ExprNode::BinOp { lhs, rhs, .. } => {
                uses_variable(ctx, *lhs, expr_arena) || uses_variable(ctx, *rhs, expr_arena)
            }
            ExprNode::UnOp { operand, .. } => uses_variable(ctx, *operand, expr_arena),
            _ => false,
        }
}

/// Whether `id` is the join of two strings that are constants or variables.
fn is_simple_join(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    match expr_arena.get(unparenthesized(id, expr_arena)) {
        ExprNode::BinOp { op: BinOpKind::Cat | BinOpKind::Add, lhs, rhs } => {
            operand_type(ctx, id, expr_arena) == Some(VbaType::String)
                && [*lhs, *rhs].iter().all(|&part| {
                    ctx.module.types.get(&part.0) == Some(&VbaType::String)
                        && is_simple(ctx, part, expr_arena)
                })
        }
        _ => false,
    }
}

/// The `Variant` made of an operand that is not a `Variant` operator.
fn lower_operand(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<Value, LowerErrorKind> {
    let operand = evaluate_operand(ctx, id, expr_arena, arena)?;
    as_variant(ctx, operand, false, expr_arena, arena)
}

/// An operand whose evaluation has been lowered and which may still have to be
/// made a `Variant`.
enum Operand<'a> {
    /// A `Variant` as it stands.
    Ready(Value),
    /// A constant, whose temporary is taken when it is made a `Variant`.
    Literal(&'a AstLit),
    /// A value of another type.
    Typed {
        id: NodeId,
        value: NodeRef,
        ty: VbaType,
        variable: bool,
        /// The temporaries of a computed string.
        strings: Vec<i16>,
    },
}

fn ready<'a>(node: NodeRef) -> Operand<'a> {
    Operand::Ready(Value { node, owned: None, strings: Vec::new() })
}

/// The value `CVar(x)` stands for, where it is `x` made a `Variant` as `x`
/// would be of itself: `x` is a constant, a variable, an element, a field or a
/// number. `None` for anything else.
pub(super) fn cvar_operand(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<NodeId> {
    let (Some(BuiltinCall::Convert(VbaType::Variant)), ExprNode::Call { args, .. }) =
        (ctx.module.builtins.get(&id.0), expr_arena.get(id))
    else {
        return None;
    };
    let arg = without_grouping(single_index(*args, expr_arena)?, expr_arena);
    if let Some(inner) = cvar_operand(ctx, arg, expr_arena) {
        return Some(inner);
    }
    let empty = matches!(
        expr_arena.get(arg),
        ExprNode::Literal { lit: AstLit::Empty | AstLit::Null }
    );
    let held = !matches!(expr_arena.get(arg), ExprNode::Paren { .. })
        && (is_simple(ctx, arg, expr_arena) && fixed_length(ctx, arg).is_none()
            || is_number_value(ctx, arg, expr_arena));
    let object = operand_type(ctx, arg, expr_arena) == Some(VbaType::Object);
    (held && !empty && !object && !is_computed_value(ctx, arg, expr_arena)).then_some(arg)
}

/// One side of an operator: a nested operator, `Empty` and `Null` are
/// `Variant`s already, with temporaries taken where they are written.
fn evaluate_side<'a>(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &'a ExprArena,
    arena: &mut NodeArena,
    releases: &mut Releases,
) -> Result<Operand<'a>, LowerErrorKind> {
    // `CVar` makes its `Variant` where it is written, and a constant made one
    // that way keeps no type of its own.
    if let Some(arg) = cvar_operand(ctx, id, expr_arena) {
        let operand = evaluate_operand(ctx, arg, expr_arena, arena)?;
        return as_variant(ctx, operand, false, expr_arena, arena).map(Operand::Ready);
    }
    if is_computed_variant(ctx, id, expr_arena) {
        return lower_computed_variant(ctx, id, expr_arena, arena, releases).map(Operand::Ready);
    }
    if let ExprNode::Literal { lit: lit @ (AstLit::Empty | AstLit::Null) } = expr_arena.get(id) {
        return Ok(ready(lower_constant(ctx, lit, false, arena)?));
    }
    let mut operand = evaluate_operand(ctx, id, expr_arena, arena)?;
    if let Operand::Typed { strings, .. } = &mut operand {
        releases.strings.append(strings);
    }
    Ok(operand)
}

/// An operand that is not itself a `Variant` operator: a constant, a variable
/// or a computed value.
fn evaluate_operand<'a>(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &'a ExprArena,
    arena: &mut NodeArena,
) -> Result<Operand<'a>, LowerErrorKind> {
    if let ExprNode::Literal { lit } = expr_arena.get(id) {
        return Ok(Operand::Literal(lit));
    }
    if let Some(slot) = variant_field(ctx, id, expr_arena) {
        return Ok(Operand::Ready(Value {
            node: variant_variable(ctx, slot, arena),
            owned: None,
            strings: Vec::new(),
        }));
    }
    let constant_name = is_constant_name(ctx, id);
    let variable = !constant_name && is_variable(ctx, id, expr_arena);
    // A `Variant` variable is the operand itself: its address is taken as it
    // stands, with no conversion and no temporary.
    if variable && ctx.module.types.get(&id.0) == Some(&VbaType::Variant) {
        return Ok(ready(lower_expr(ctx, id, expr_arena, arena)?));
    }
    let ty = if variable {
        let resolution = ctx.module.resolutions.get(&id.0).ok_or(LowerErrorKind::Unresolved)?;
        let (_, ty) = variable_slot(ctx, resolution)?;
        ty.clone()
    } else if is_array_element(ctx, id, expr_arena) {
        let ty = operand_type(ctx, id, expr_arena).ok_or(LowerErrorKind::Unresolved)?;
        // A `Variant` element is the operand itself, as a variable is.
        if ty == VbaType::Variant {
            return Ok(ready(lower_variant_element_operand(ctx, id, expr_arena, arena)?));
        }
        ty
    } else if constant_name || is_number_value(ctx, id, expr_arena) || is_simple_join(ctx, id, expr_arena)
    {
        operand_type(ctx, id, expr_arena).ok_or(LowerErrorKind::Unresolved)?
    } else if is_computed_string(ctx, id, expr_arena) {
        VbaType::String
    } else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let mut strings = Vec::new();
    let value = if !variable && is_computed_string(ctx, id, expr_arena) {
        let mut code = Code::new();
        strings = emit_computed_string(ctx, id, expr_arena, &mut code)?;
        string_bytes(&code, arena)
    } else {
        lower_expr(ctx, id, expr_arena, arena)?
    };
    Ok(Operand::Typed { id, value, ty, variable, strings })
}

/// Make a `Variant` of an evaluated operand.
fn as_variant(
    ctx: &LowerCtx,
    operand: Operand,
    compared: bool,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<Value, LowerErrorKind> {
    let plain = |node| Ok(Value { node, owned: None, strings: Vec::new() });
    let (id, value, ty, variable, strings) = match operand {
        Operand::Ready(value) => return Ok(value),
        Operand::Literal(lit) => return plain(lower_constant(ctx, lit, compared, arena)?),
        Operand::Typed { id, value, ty, variable, strings } => (id, value, ty, variable, strings),
    };
    let constant_name = is_constant_name(ctx, id);
    let source = match &ty {
        VbaType::String => conversion_tag(&ty).ok_or(LowerErrorKind::UnsupportedType)?,
        _ if is_numeric(Some(ty.clone())) => {
            conversion_tag(&ty).ok_or(LowerErrorKind::UnsupportedType)?
        }
        _ => return Err(LowerErrorKind::UnsupportedType),
    };
    // A value made of constants alone, and computed now, is one constant.
    if !variable {
        if let Some((vt, bits)) = constant_value(arena, value, &ty) {
            return plain(variant_constant(ctx, vt, bits, compared, arena));
        }
    }
    // The `Variant` made of a computed string owns it.
    // A `String` element is borrowed, as a variable is.
    let owns = !variable
        && !constant_name
        && !is_array_element(ctx, id, expr_arena)
        && ty == VbaType::String;
    let offset = ctx.take_temp(10, owns);
    let temp = temporary(offset, arena);
    let mut node = NodeArena::node(CONVERSION, VARIANT, value.0, u32::from(source), temp.0, 0);
    if compared {
        node.w[1] |= TYPED_CONVERSION;
    }
    // The `Variant` made of a `Boolean` is released too, though it holds
    // nothing.
    let listed = owns || (ty == VbaType::Boolean && !constant_name);
    Ok(Value { node: arena.alloc(node), owned: listed.then_some(offset), strings })
}

/// The number a `String` is made of, implicitly or by `CStr`: read or computed
/// from something read, not a constant.
pub(super) fn converted_number(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    is_numeric(operand_type(ctx, id, expr_arena))
        && uses_variable(ctx, id, expr_arena)
        && (is_plain_value(ctx, id, expr_arena) || is_number_value(ctx, id, expr_arena))
}

/// A constant, variable or element that is read as it stands.
pub(super) fn is_plain_value(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    is_simple(ctx, id, expr_arena) && fixed_length(ctx, id).is_none()
}

/// The argument of `CStr(number)`.
fn cstr_argument(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<NodeId> {
    let (Some(BuiltinCall::Convert(VbaType::String)), ExprNode::Call { args, .. }) =
        (ctx.module.builtins.get(&id.0), expr_arena.get(id))
    else {
        return None;
    };
    single_index(*args, expr_arena)
        .map(|arg| unparenthesized(arg, expr_arena))
        .filter(|&arg| converted_number(ctx, arg, expr_arena))
}

/// The operands of a `&` chain that makes a `String` when run.
fn join_operands(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> Option<Vec<NodeId>> {
    if join_parts(ctx, id, expr_arena).is_none()
        || operand_type(ctx, id, expr_arena) != Some(VbaType::String)
    {
        return None;
    }
    let operands = join_leaves(ctx, id, expr_arena);
    let call = |part| string_call(ctx, part, expr_arena).is_some();
    let joinable = operands.iter().all(|&part| {
        call(part)
            || (ctx.module.types.get(&part.0) == Some(&VbaType::String)
                && is_plain_value(ctx, part, expr_arena))
            || converted_number(ctx, part, expr_arena)
    });
    joinable.then_some(operands)
}

/// A `String` that is made when the statement runs: a join, a number converted
/// by `CStr` or a procedure's result.
pub(super) fn is_computed_string(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    string_call(ctx, id, expr_arena).is_some()
        || cstr_argument(ctx, id, expr_arena).is_some()
        || join_operands(ctx, id, expr_arena).is_some()
}

/// Whether evaluating `id` makes a string or `Variant` that has to be held in a
/// temporary and released.
pub(super) fn is_computed_value(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let id = without_grouping(id, expr_arena);
    is_computed_string(ctx, id, expr_arena)
        || is_computed_variant(ctx, id, expr_arena)
        || class_string_read(ctx, id, expr_arena).is_some()
}

/// Push a computed string, returning the temporaries made on the way.
pub(super) fn emit_computed_string(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<Vec<i16>, LowerErrorKind> {
    if let Some(call) = string_call(ctx, id, expr_arena) {
        emit_string_call(ctx, id, call, expr_arena, out)?;
    } else if let Some(source) = cstr_argument(ctx, id, expr_arena) {
        let (value, _) = lower_converted(ctx, source, expr_arena, Some(STRING), 2)?;
        out.append(&value);
    } else {
        join_operands(ctx, id, expr_arena).ok_or(LowerErrorKind::UnsupportedNode)?;
        return emit_concat_operands(ctx, id, expr_arena, out);
    }
    Ok(Vec::new())
}

/// The value assigned into a `String` array element, pushed. A computed string
/// is kept in a temporary, listed in the result for release after the
/// statement, and copied from there. So is the string a `Variant` operator's
/// result is converted into.
pub(super) fn lower_string_element_value(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<Releases, LowerErrorKind> {
    let id = unparenthesized(id, expr_arena);
    let only_strings = |strings| Releases { strings, ..Releases::default() };
    if is_computed_variant(ctx, id, expr_arena) {
        let mut arena = NodeArena::new();
        let mut releases = Releases::default();
        let value = lower_computed_variant(ctx, id, expr_arena, &mut arena, &mut releases)?;
        releases.variants.extend(value.owned);
        let mut node =
            NodeArena::node(CONVERSION, STRING, value.node.0, u32::from(VARIANT), 0, 0);
        node.w[1] = FROM_TEMPORARY;
        let node = arena.alloc(node);
        let mut emitter = Emitter::new(&arena);
        emitter.emit_expr(node, 2);
        out.append(&emitter.into_code());
        releases.strings.push(alloc_concat_temp(ctx, out));
        return Ok(releases);
    }
    // A class's string is read into a temporary and copied from there.
    if let Some(read) = class_string_read(ctx, id, expr_arena) {
        let temp = emit_class_string_read(ctx, read, out)?;
        return Ok(only_strings(vec![temp]));
    }
    // A returned string is computed: kept in a temporary and copied.
    if let Some(call) = string_call(ctx, id, expr_arena) {
        emit_string_call(ctx, id, call, expr_arena, out)?;
        return Ok(only_strings(vec![alloc_concat_temp(ctx, out)]));
    }
    let ty = operand_type(ctx, id, expr_arena).ok_or(LowerErrorKind::Unresolved)?;
    let refused = Err(LowerErrorKind::UnsupportedNode);
    let simple = |id: NodeId| is_plain_value(ctx, id, expr_arena);
    let number = |id: NodeId| converted_number(ctx, id, expr_arena);
    let mut temps = Vec::new();
    if join_parts(ctx, id, expr_arena).is_some() {
        let operands = join_leaves(ctx, id, expr_arena);
        let joinable = operands.iter().all(|&part| {
            let part_type = ctx.module.types.get(&part.0);
            string_call(ctx, part, expr_arena).is_some()
                || class_string_read(ctx, part, expr_arena).is_some()
                || (part_type == Some(&VbaType::String) && simple(part))
                || number(part)
        });
        if ty != VbaType::String || !joinable {
            return refused;
        }
        temps = emit_concat_operands(ctx, id, expr_arena, out)?;
    } else if ty == VbaType::String && simple(id) {
        out.append(&lower_expr_to_bytes(ctx, id, expr_arena)?);
        return Ok(only_strings(temps));
    } else if ty == VbaType::Variant && (is_variable(ctx, id, expr_arena)
        || is_array_element(ctx, id, expr_arena)
        || variant_field(ctx, id, expr_arena).is_some())
    {
        let mut arena = NodeArena::new();
        let value = if is_array_element(ctx, id, expr_arena) {
            lower_variant_element_value(ctx, id, expr_arena, &mut arena)?
        } else {
            lower_operand(ctx, id, expr_arena, &mut arena)?.node
        };
        let mut emitter = Emitter::new(&arena);
        emitter.emit_expr(value, 2);
        emitter.emit_conversion(i32::from(STRING), i32::from(VARIANT));
        out.append(&emitter.into_code());
    } else {
        // A number converted, implicitly or by `CStr`.
        let source = match (ctx.module.builtins.get(&id.0), expr_arena.get(id)) {
            (Some(BuiltinCall::Convert(_)), ExprNode::Call { args, .. })
                if ty == VbaType::String =>
            {
                single_index(*args, expr_arena).map(|arg| unparenthesized(arg, expr_arena))
            }
            _ => Some(id),
        };
        let Some(source) = source.filter(|&source| number(source)) else {
            return refused;
        };
        let (value, _) = lower_converted(ctx, source, expr_arena, Some(STRING), 2)?;
        out.append(&value);
    }
    temps.push(alloc_concat_temp(ctx, out));
    Ok(only_strings(temps))
}

/// The `Variant` type and value of a node that is a constant of type `ty`.
fn constant_value(arena: &NodeArena, node: NodeRef, ty: &VbaType) -> Option<(u32, u64)> {
    let raw = *arena.get(node);
    let bits = u64::from(raw.w[4]) | (u64::from(raw.w[5]) << 32);
    let whole = u64::from(raw.w[4]);
    Some(match (raw.opcode(), ty) {
        (1, VbaType::Boolean) => (11, u64::from(raw.w[4] != 0)),
        (1, VbaType::Byte) => (17, whole & 0xff),
        (1, VbaType::Integer) => (2, whole & 0xffff),
        (1, VbaType::Long) => (3, whole),
        (2, VbaType::Currency) => (6, bits),
        (3, VbaType::Single) => (4, u64::from((f64::from_bits(bits) as f32).to_bits())),
        (3, VbaType::Double) => (5, bits),
        (3, VbaType::Date) => (7, bits),
        (0x79, VbaType::String) => (8, whole),
        _ => return None,
    })
}

/// Evaluate a `Variant` `Select Case` subject into the temporary it is held
/// in: a variable, element or field is copied there, a computed value moved.
pub(super) fn store_variant_subject(
    ctx: &LowerCtx,
    id: NodeId,
    frame: usize,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<i16, LowerErrorKind> {
    let id = without_grouping(id, expr_arena);
    let mut offset = 0;
    releasing_after_move(ctx, out, |out| {
        let mut arena = NodeArena::new();
        let mut releases = Releases::default();
        let computed = is_computed_variant(ctx, id, expr_arena);
        let value = if computed {
            lower_computed_variant(ctx, id, expr_arena, &mut arena, &mut releases)?
        } else if is_variant_place(ctx, id, expr_arena) {
            match evaluate_operand(ctx, id, expr_arena, &mut arena)? {
                Operand::Ready(value) => value,
                _ => return Err(LowerErrorKind::UnsupportedNode),
            }
        } else {
            return Err(LowerErrorKind::UnsupportedNode);
        };
        offset = ctx.temps.borrow_mut().hold(frame);
        let mut emitter = Emitter::new(&arena);
        emitter.emit_expr(value.node, 2);
        out.append(&emitter.into_code());
        let mut moved = 0;
        if computed {
            moved = ctx.owned_in(&Releases {
                variants: value.owned.into_iter().collect(),
                ..Releases::default()
            });
            emit_variant_move(ctx, Slot::Frame(offset), out);
        } else {
            emit_variant_copy(ctx, Slot::Frame(offset), out);
        }
        release_all(ctx, releases);
        Ok(moved)
    })?;
    Ok(offset)
}

/// Whether `id` names a variable, array element or record field.
fn is_variant_place(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    is_variable(ctx, id, expr_arena)
        || is_array_element(ctx, id, expr_arena)
        || variant_field(ctx, id, expr_arena).is_some()
}

/// The test of one clause of a `Case` of a `Variant` subject. Every value is
/// made a `Variant`, a constant keeping no type of its own, and the upper end
/// of a range is made one first.
pub(super) fn variant_clause_test(
    ctx: &LowerCtx,
    clause_id: NodeId,
    subject: i16,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let boolean = conversion_tag(&VbaType::Boolean).ok_or(LowerErrorKind::UnsupportedType)?;
    let (ids, op) = match expr_arena.get(clause_id) {
        ExprNode::RangeTo { lo, hi } => (vec![*lo, *hi], None),
        ExprNode::CaseIs { op, rhs } => {
            let opcode = binop_node_opcode(*op).ok_or(LowerErrorKind::UnsupportedNode)?;
            (vec![*rhs], Some(opcode))
        }
        // A bare value is compared with `=`.
        _ => {
            let equals = binop_node_opcode(BinOpKind::Eq).ok_or(LowerErrorKind::UnsupportedNode)?;
            (vec![clause_id], Some(equals))
        }
    };
    let mut arena = NodeArena::new();
    let subject = variant_variable(ctx, Slot::Frame(subject), &mut arena);
    let mut releases = Releases::default();
    let mut operands = Vec::with_capacity(ids.len());
    for id in ids {
        let id = without_grouping(id, expr_arena);
        operands.push(evaluate_side(ctx, id, expr_arena, &mut arena, &mut releases)?);
    }
    let mut values = Vec::with_capacity(operands.len());
    for operand in operands.into_iter().rev() {
        let value = as_variant(ctx, operand, false, expr_arena, &mut arena)?;
        releases.variants.extend(value.owned);
        values.push(value.node);
    }
    values.reverse();
    release_all(ctx, releases);
    let mut emitter;
    match op {
        Some(opcode) => {
            let test = ctx.alloc_comparison(&mut arena, opcode, boolean, subject, values[0]);
            emitter = Emitter::new(&arena);
            emitter.emit_expr(test, 2);
        }
        None => {
            emitter = Emitter::new(&arena);
            emitter.emit_expr(subject, 2);
            for value in values {
                emitter.emit_expr(value, 2);
            }
            emitter.emit_range_test(VARIANT, ctx.compares_text());
        }
    }
    Ok(emitter.into_code())
}

pub(super) fn variant_variable(ctx: &LowerCtx, slot: Slot, arena: &mut NodeArena) -> NodeRef {
    let mut address = Code::new();
    slot.emit_address(ctx, &mut address);
    let blob = arena.alloc_code(&address);
    arena.alloc(NodeArena::node(0x7e, VARIANT, blob, address.len() as u32, 0, 0))
}

fn lower_constant(
    ctx: &LowerCtx,
    lit: &AstLit,
    compared: bool,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let (vt, value): (u32, u64) = match lit {
        AstLit::Int(v) => (2, u64::from(*v as u16)),
        AstLit::Long(v) => (3, u64::from(*v as u32)),
        AstLit::Single(v) => (4, u64::from(v.to_bits())),
        AstLit::Double(v) => (5, v.to_bits()),
        AstLit::Currency(v) => (6, *v as u64),
        AstLit::Date(v) => (7, v.to_bits()),
        AstLit::Str(s) => (8, u64::from(arena.alloc_constant(Constant::Str(s.to_string())))),
        AstLit::Bool(v) => (11, u64::from(*v)),
        // Already `Variant`s, so a comparison leaves them as they are.
        AstLit::Empty => (0, 0),
        AstLit::Null => (1, 0),
    };
    Ok(variant_constant(ctx, vt, value, compared, arena))
}

fn variant_constant(
    ctx: &LowerCtx,
    vt: u32,
    value: u64,
    compared: bool,
    arena: &mut NodeArena,
) -> NodeRef {
    let temp = temporary(ctx.take_temp(10, false), arena);
    let (low, high) = (value as u32, (value >> 32) as u32);
    let mut node = NodeArena::node(VARIANT_CONSTANT, VARIANT, vt, low, temp.0, high);
    // `Empty` (0) and `Null` (1) are compared as they are.
    if compared && vt > 1 {
        node.w[1] |= TYPED_CONSTANT;
    }
    arena.alloc(node)
}

/// The `Variant` a `ByVal` parameter takes, pushed, from anything but a
/// variable, an element or a function call. What it keeps is released by the
/// statement.
pub(super) fn variant_argument(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let (code, root) = start_variant_argument(ctx, id, expr_arena)?;
    release_all(ctx, root);
    Ok(code)
}

/// [`variant_argument`], with what holds the value itself not yet listed for
/// release.
pub(super) fn start_variant_argument(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<(Code, Releases), LowerErrorKind> {
    if ctx.statement_releases.borrow().is_none() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let mut arena = NodeArena::new();
    let mut releases = Releases::default();
    let value = if is_computed_variant(ctx, id, expr_arena) {
        // The result of a call is not passed on yet.
        if runtime_variant_call(ctx, id, expr_arena).is_some()
            || variant_call(ctx, id, expr_arena).is_some()
        {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        lower_computed_variant(ctx, id, expr_arena, &mut arena, &mut releases)?
    } else {
        lower_operand(ctx, id, expr_arena, &mut arena)?
    };
    releases.strings.extend(value.strings);
    release_all(ctx, releases);
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(value.node, ARGUMENT);
    // `InStr` leaves the address of its result, as an operator does, which is
    // then pushed by value.
    if variant_instr(ctx, id, expr_arena).is_some() {
        emitter.emit_validate_type_operation(i32::from(VARIANT), 0, ARGUMENT);
    }
    Ok((emitter.into_code(), only_variants(value.owned)))
}

/// The `Variant` that stands for an omitted argument: an error value saying no
/// argument was given.
fn missing_constant(ctx: &LowerCtx, arena: &mut NodeArena) -> NodeRef {
    const ERROR: u32 = 10;
    const PARAMETER_NOT_FOUND: u64 = 0x8002_0004;
    const OMITTED: u32 = 0x8000;
    let node = variant_constant(ctx, ERROR, PARAMETER_NOT_FOUND, false, arena);
    let mut omitted = *arena.get(node);
    omitted.w[1] |= OMITTED;
    arena.alloc(omitted)
}

/// An omitted argument of a `ByVal Variant` parameter without a default.
pub(super) fn missing_by_value(ctx: &LowerCtx) -> Result<Code, LowerErrorKind> {
    if ctx.statement_releases.borrow().is_none() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let mut arena = NodeArena::new();
    let node = missing_constant(ctx, &mut arena);
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(node, ARGUMENT);
    Ok(emitter.into_code())
}

/// An omitted argument of a `ByRef Variant` parameter without a default: the
/// address of a temporary the statement releases.
pub(super) fn missing_by_reference(ctx: &LowerCtx) -> Result<Code, LowerErrorKind> {
    if ctx.statement_releases.borrow().is_none() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let mut arena = NodeArena::new();
    let node = missing_constant(ctx, &mut arena);
    let offset = ctx.take_temp(10, true);
    let mut remade = *arena.get(node);
    remade.w[6] = temporary(offset, &mut arena).0;
    let node = arena.alloc(remade);
    let mut releases = Releases::default();
    releases.variants.push(offset);
    release_all(ctx, releases);
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(node, 2);
    Ok(emitter.into_code())
}

/// The address of the `Variant` a `ByRef` parameter takes for a value of
/// another type, pushed. The procedure may store anything in it, so it is a
/// temporary the statement releases.
pub(super) fn variant_reference_argument(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    if ctx.statement_releases.borrow().is_none() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let ty = operand_type(ctx, id, expr_arena);
    // A bracketed `Variant` variable is copied: not implemented.
    if ty == Some(VbaType::Variant) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let mut arena = NodeArena::new();
    let value = lower_operand(ctx, id, expr_arena, &mut arena)?;
    let mut releases = Releases::default();
    releases.strings.extend(value.strings);
    let made = *arena.get(value.node);
    let constant = made.w[0] & 0xffff == VARIANT_CONSTANT as u32;
    // `Empty` and `Null` are not implemented.
    if constant && made.w[4] <= 1 {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // A string that a constant or variable holds is copied into a second
    // temporary. Anything else is made in the temporary that is passed.
    let held_string = if constant {
        made.w[4] == 8
    } else {
        ty == Some(VbaType::String) && value.owned.is_none()
    };
    let mut node = value.node;
    // A number or date gets a temporary whose contents are released, in place
    // of the one it was first given.
    if !held_string && value.owned.is_none() && ty != Some(VbaType::String) {
        let offset = ctx.take_temp(10, true);
        let mut remade = made;
        remade.w[6] = temporary(offset, &mut arena).0;
        node = arena.alloc(remade);
        releases.variants.push(offset);
    }
    releases.variants.extend(value.owned);
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(node, 2);
    let copy = held_string.then(|| {
        let offset = ctx.take_temp(10, true);
        emitter.emit_variant_copy_to_temporary(offset);
        releases.variants.push(offset);
        offset
    });
    let mut code = emitter.into_code();
    if let Some(offset) = copy {
        Slot::Frame(offset).emit_address(ctx, &mut code);
    }
    release_all(ctx, releases);
    Ok(code)
}

/// The number of type `tag` had from the `Variant` an operator or a call
/// computes. What it keeps is released by the statement, except what holds the
/// value itself, which the last value returned lists.
pub(super) fn start_number_from_variant(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
    tag: u16,
) -> Result<(NodeArena, NodeRef, Releases), LowerErrorKind> {
    if ctx.statement_releases.borrow().is_none() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let mut arena = NodeArena::new();
    let mut releases = Releases::default();
    let value = lower_computed_variant(ctx, id, expr_arena, &mut arena, &mut releases)?;
    releases.strings.extend(value.strings);
    release_all(ctx, releases);
    let root = only_variants(value.owned);
    let node = NodeArena::node(CONVERSION, tag, value.node.0, u32::from(VARIANT), 0, 0);
    let node = arena.alloc(node);
    Ok((arena, node, root))
}

fn only_variants(temps: impl IntoIterator<Item = i16>) -> Releases {
    Releases { variants: temps.into_iter().collect(), ..Releases::default() }
}

/// The `String` a `ByVal` parameter takes from a `Variant`, pushed: the value
/// is converted straight into a temporary (`fd fe`) which the statement
/// releases, whether the `Variant` is a variable, a record field, an array
/// element or computed. Returns `None` for a value of another type. The value
/// is made here; what is returned takes the temporary.
pub(super) fn start_string_from_variant<'a>(
    ctx: &'a LowerCtx<'_>,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<Option<Conversion<'a>>, LowerErrorKind> {
    let inner = unparenthesized(id, expr_arena);
    let mut arena = NodeArena::new();
    let mut releases = Releases::default();
    let mut root = Releases::default();
    let held = ctx.module.types.get(&inner.0) == Some(&VbaType::Variant);
    let value = if is_computed_variant(ctx, id, expr_arena) {
        let value = lower_computed_variant(ctx, id, expr_arena, &mut arena, &mut releases)?;
        root = only_variants(value.owned);
        releases.strings.extend(value.strings);
        Some(value.node)
    } else if held && (is_variable(ctx, inner, expr_arena) || variant_field(ctx, inner, expr_arena).is_some())
    {
        Some(variant_address(ctx, inner, expr_arena, &mut arena)?)
    } else if held && is_array_element(ctx, inner, expr_arena) {
        // The element is read as an assignment of it reads it.
        Some(lower_variant_element_value(ctx, inner, expr_arena, &mut arena)?)
    } else {
        None
    };
    let Some(value) = value else {
        return Ok(None);
    };
    if ctx.statement_releases.borrow().is_none() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    release_all(ctx, releases);
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(value, 2);
    let mut code = emitter.into_code();
    Ok(Some(Box::new(move || {
        release_all(ctx, root);
        let temp = ctx.take_temp(5, true);
        code.extend_from_slice(&[0xfd, 0xfe]);
        code.extend_from_slice(&temp.to_le_bytes());
        release(ctx, vec![temp]);
        Ok(code)
    })))
}

/// The `String` made of the `Variant` an operator or a call computes, pushed.
/// What it keeps is released by the statement, except what holds the value
/// itself, which the second value returned lists.
pub(super) fn start_string_from_computed(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<(Code, Releases), LowerErrorKind> {
    let (mut arena, root, held) = start_number_from_variant(ctx, id, expr_arena, STRING)?;
    let mut node = *arena.get(root);
    node.w[1] = FROM_TEMPORARY;
    let root = arena.alloc(node);
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(root, 2);
    Ok((emitter.into_code(), held))
}

/// The address of the `Variant` an operator or a call computes, pushed. What it
/// keeps is released by the statement, except what holds the value itself,
/// which the second value returned lists.
pub(super) fn start_computed_variant_address(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<(Code, Releases), LowerErrorKind> {
    if ctx.statement_releases.borrow().is_none() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let mut arena = NodeArena::new();
    let mut releases = Releases::default();
    let value = lower_computed_variant(ctx, id, expr_arena, &mut arena, &mut releases)?;
    releases.strings.extend(value.strings);
    release_all(ctx, releases);
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(value.node, 2);
    Ok((emitter.into_code(), only_variants(value.owned)))
}
