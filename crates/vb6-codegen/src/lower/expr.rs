use crate::constants::{Code, Constant};
use vb6_sema::sema::{operator_types, unary_type, ConstantValue};

use super::project::{named_type, NamedType};
use super::assign::{variable_slot, Slot};
use super::variant_operators::variant_variable;
use super::data::record_layout;
use vb6_sema::sema::ExternalDecl;
use super::*;
use super::coerce::{self, conversion_tag, convert};
use super::decl::*;
use super::bounds::{bound_function, lower_bound};
use super::intrinsics::*;
use super::stmt::*;


// ── Expression lowering ───────────────────────────────────────────────────────

pub(super) fn lower_expr(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    lower_expr_coerced(ctx, node_id, expr_arena, arena, None)
}

/// Like `lower_expr` but when `coerce_tag` is `Some(tag)`, integer literals are
/// emitted with that type tag instead of their natural type.  This implements
/// VB6's implicit widening of integer literals to match their context type.
pub(super) fn lower_expr_coerced(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    coerce_tag: Option<u16>,
) -> Result<NodeRef, LowerErrorKind> {
    let result = lower_expr_node(ctx, node_id, expr_arena, arena, coerce_tag);
    if result.is_err() && ctx.error_position.get().is_none() {
        if let Some(position) = position::first_token(node_id, expr_arena, &ctx.module.node_spans) {
            ctx.error_position.set(Some(Some(position)));
        }
    }
    result
}

fn lower_expr_node(
    ctx: &LowerCtx,
    node_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
    coerce_tag: Option<u16>,
) -> Result<NodeRef, LowerErrorKind> {
    // A function's name without parentheses, on its own or after a module
    // name, calls it with no arguments.
    if matches!(expr_arena.get(node_id), ExprNode::NameRef { .. } | ExprNode::MemberAccess { .. })
        && names_procedure(ctx.module.resolutions.get(&node_id.0))
    {
        return lower_user_function_operand(ctx, node_id, node_id, node_id, expr_arena, arena);
    }
    let qualifier = match expr_arena.get(node_id) {
        ExprNode::MemberAccess { base, .. } => Some(*base),
        _ => None,
    };
    if let Some(value) = ctx.enum_value(node_id, qualifier) {
        return lower_lit(&AstLit::Long(value?), arena);
    }
    // A constant of another module or of a referenced library.
    if let Some(constant) = ctx.module.outside_constants.get(&node_id.0) {
        // TODO(not implemented): a name whose type as an operand is not the
        // constant's, which would be converted from the wrong type.
        if ctx.module.types.get(&node_id.0) != Some(&constant.vba_type) {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        return match &constant.value {
            ConstantValue::Literal(literal) => typed_constant(literal, &constant.vba_type, arena),
            ConstantValue::NoString => Ok(alloc_null_string(arena)),
        };
    }
    match expr_arena.get(node_id) {
        ExprNode::Literal { lit } => {
            // A string literal pushes its constant-table entry (synthetic node
            // 0x79); other literals fold in place.
            if let AstLit::Str(s) = lit {
                return Ok(alloc_string_literal(s, arena));
            }
            lower_lit_coerced(lit, coerce_tag, arena)
        }
        ExprNode::NameRef { .. } => lower_name_ref(ctx, node_id, arena),
        ExprNode::MemberAccess { base, member, bang, .. } => {
            let (base, member, bang) = (*base, *member, *bang);
            // `Module.name`: the member node itself carries the declaration.
            if ctx.module.resolutions.get(&node_id.0).is_some_and(|r| ctx.module_variable(r).is_some()) {
                lower_name_ref(ctx, node_id, arena)
            } else if member_access_base_is_class(ctx.module, base) {
                lower_class_field_get(ctx, base, node_id, bang, arena)
            } else {
                lower_udt_field_access(ctx, node_id, base, member, bang, arena)
            }
        }
        ExprNode::BinOp { op, lhs, rhs } => {
            let (op, lhs_id, rhs_id) = (*op, *lhs, *rhs);
            let value = lower_binop(ctx, op, lhs_id, rhs_id, expr_arena, arena)?;
            if arena.get(value).opcode() == i32::from(join_opcode()) {
                require_string_receiver(ctx, node_id, [lhs_id, rhs_id], expr_arena)?;
            }
            Ok(value)
        }
        ExprNode::UnOp { op, operand } => {
            let (op, operand_id) = (*op, *operand);
            let node = lower_unop(ctx, op, operand_id, expr_arena, arena)?;
            // A computed `Integer` constant widens in place, as a literal does.
            let raw = *arena.get(node);
            Ok(match coerce_tag {
                Some(tag @ (5 | 6 | 8)) if raw.opcode() == 1 && raw.type_tag() == 6 => {
                    arena.alloc(NodeArena::node(1, tag, raw.w[4], 0, 0, 0))
                }
                _ => node,
            })
        }
        ExprNode::Paren { inner } => {
            let inner_id = *inner;
            lower_expr_coerced(ctx, inner_id, expr_arena, arena, coerce_tag)
        }
        ExprNode::Call { func, args } => {
            lower_call_expr(ctx, node_id, *func, *args, expr_arena, arena)
        }
        ExprNode::TypeOf { expr, type_spec } => {
            super::objects::lower_type_of(ctx, *expr, *type_spec, expr_arena, arena)
        }
        _ => Err(LowerErrorKind::UnsupportedNode),
    }
}

/// Allocate the push node of a string literal.
fn alloc_string_literal(s: &str, arena: &mut NodeArena) -> NodeRef {
    let id = arena.alloc_constant(Constant::Str(s.to_string()));
    arena.alloc(NodeArena::node(0x79, 0x10, id, 0, 0, 0))
}

/// The node flag of a string constant that is no string at all.
const NO_STRING: u32 = 0x8000;

/// Allocate the push node of no string at all, which is not the empty text.
fn alloc_null_string(arena: &mut NodeArena) -> NodeRef {
    let mut node = NodeArena::node(4, 0x10, 0, 0, 0, 0);
    node.w[1] = NO_STRING;
    arena.alloc(node)
}

/// The constant-table entry of the runtime function a call names.
pub(super) fn runtime_callee(expr_arena: &ExprArena, func: NodeId) -> Result<Constant, LowerErrorKind> {
    match expr_arena.get(func) {
        ExprNode::NameRef { sym, suffix } => Ok(Constant::Runtime { name: *sym, suffix: *suffix }),
        _ => Err(LowerErrorKind::UnsupportedNode),
    }
}

/// A call expression used as an operand: a user Function call, `InStr`, or a
/// single-argument runtime intrinsic (type conversion, dedicated-opcode unary,
/// numeric-result runtime call).
fn lower_call_expr(
    ctx: &LowerCtx,
    node_id: NodeId,
    func: NodeId,
    args_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    // A user Function call used as an expression operand: emit the call
    // (0x5e, result left on the stack) into a byte blob wrapped in a 0x7e
    // node, so it composes with the enclosing operator.
    if !ctx.module.builtins.contains_key(&node_id.0)
        && names_procedure(ctx.module.resolutions.get(&func.0))
    {
        return lower_user_function_operand(ctx, node_id, func, args_id, expr_arena, arena);
    }
    if let Some(BuiltinCall::Instr { three_arg }) = ctx.module.builtins.get(&node_id.0) {
        return lower_instr_operand(ctx, *three_arg, args_id, expr_arena, arena);
    }
    if let Some(bound) = bound_function(ctx, func, expr_arena) {
        return lower_bound(ctx, bound, node_id, args_id, expr_arena, arena);
    }
    if !ctx.module.builtins.contains_key(&node_id.0) {
        let element = super::element::lower_array_element(ctx, func, args_id, expr_arena, arena)?;
        if let Some(element) = element {
            return Ok(element);
        }
    }
    let arg = single_index(args_id, expr_arena).ok_or(LowerErrorKind::UnsupportedNode)?;
    match ctx.module.builtins.get(&node_id.0) {
        Some(BuiltinCall::Convert(t)) => {
            let new_string = *t == VbaType::String
                && ctx.module.types.get(&arg.0) != Some(&VbaType::String);
            if new_string && ctx.string_receiver.get() != Some(node_id) {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            lower_convert_operand(ctx, t, arg, expr_arena, arena)
        }
        Some(BuiltinCall::Unary(k)) => lower_unary_operand(ctx, node_id, *k, arg, expr_arena, arena),
        Some(BuiltinCall::RuntimeNumeric { ret, .. }) => lower_runtime_numeric_operand(ctx, ret, arg, runtime_callee(expr_arena, func)?, arena),
        // A String-returning runtime intrinsic is handled as an assignment
        // (it writes a result temp); using one as an expression operand is
        // not yet supported. `InStr` is handled by the dedicated-opcode path
        // above (early return).
        Some(BuiltinCall::RuntimeVariant { .. } | BuiltinCall::RuntimeString { .. })
        | Some(BuiltinCall::Instr { .. }) | None => {
            Err(LowerErrorKind::UnsupportedNode)
        }
    }
}

/// A user Function call as an operand: the call bytes wrapped in a 0x7e blob
/// node typed with the function's return type.
fn lower_user_function_operand(
    ctx: &LowerCtx,
    node_id: NodeId,
    func: NodeId,
    args_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    // A string, object, array or `Variant` result used here is a temporary to
    // be released afterwards, which is not implemented.
    let result = ctx
        .module
        .resolutions
        .get(&func.0)
        .and_then(|resolution| ctx.procedure(resolution))
        .map(|(proc, _)| ResultKind::of(ctx.module, proc))
        .transpose()?
        .flatten();
    if matches!(
        result,
        Some(ResultKind::String | ResultKind::Object | ResultKind::Array | ResultKind::Variant)
    ) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let own = super::class::own_function_result(ctx, func).is_some();
    // How a floating result of an own `Function` is held as an operand is not
    // implemented.
    if own && matches!(result, Some(ResultKind::Single | ResultKind::Double)) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let mut bytes = Code::new();
    if !lower_own_function_value(ctx, func, args_id, expr_arena, &mut bytes)? {
        lower_call(ctx, func, args_id, true, expr_arena, &mut bytes)?;
    }
    let off = arena.alloc_code(&bytes);
    let ret = ctx
        .module
        .types
        .get(&node_id.0)
        .and_then(vba_type_to_node_tag)
        .unwrap_or(8);
    Ok(arena.alloc(NodeArena::node(0x7e, ret, off, bytes.len() as u32, 0, 0)))
}

/// `InStr` (2- or 3-argument): a dedicated opcode (`fe fd`) with four
/// operands pushed in order — start (Long), string1, string2, compare-mode
/// (Long) — leaving a Long result on the stack (blob node 0x7e). An omitted
/// leading start defaults to literal 1; the compare-mode is the module's
/// `Option Compare` (0 binary, 1 text, 2 database).
fn lower_instr_operand(
    ctx: &LowerCtx,
    three_arg: bool,
    args_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let arg_ids: Vec<NodeId> = match expr_arena.get(args_id) {
        ExprNode::ArgList { args } => args.clone(),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    if arg_ids.len() != if three_arg { 3 } else { 2 } {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let (start, s1, s2) = if three_arg {
        (Some(arg_ids[0]), arg_ids[1], arg_ids[2])
    } else {
        (None, arg_ids[0], arg_ids[1])
    };
    let mut bytes = Code::new();
    match start {
        Some(st) => {
            // A start made from a new string is kept at a different point,
            // which is not implemented.
            let st_value = unparenthesized(st, expr_arena);
            if super::condition::is_kept(ctx, st_value, expr_arena) {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            bytes.append(&lower_expr_to_bytes_coerced(ctx, st, expr_arena, Some(8))?)
        }
        None => bytes.extend_from_slice(&[0xf5, 0x01, 0x00, 0x00, 0x00]),
    }
    let mut strings = NodeArena::new();
    for node in super::condition::searched_strings(ctx, [s1, s2], expr_arena, &mut strings)? {
        let mut emitter = Emitter::new(&strings);
        emitter.emit_expr(node, 1);
        bytes.append(&emitter.into_code());
    }
    // The omitted compare argument follows `Option Compare`.
    bytes.push(0xf5);
    bytes.extend_from_slice(&(ctx.module.option_compare as i32).to_le_bytes());
    bytes.extend_from_slice(&[0xfe, 0xfd]);
    let off = arena.alloc_code(&bytes);
    Ok(arena.alloc(NodeArena::node(0x7e, 8, off, bytes.len() as u32, 0, 0)))
}

/// The node tag of the type recorded for `node` in the module's type table.
fn recorded_type_tag(ctx: &LowerCtx, node: NodeId) -> Option<u16> {
    ctx.module.types.get(&node.0).and_then(vba_type_to_node_tag)
}

/// A conversion function (`CInt`, `CStr`, `CDate`, ...): the argument converted
/// to the function's type. It is the conversion an assignment makes, except
/// that:
///
/// - `CSng`, `CDbl` and any conversion of a `Variant` have instructions of their
///   own;
/// - `CSng` and `CDbl` of a `Date`, and `CByte` of a `Boolean`, are
///   conversions although an assignment needs none;
/// - `CSng` rounds a computed `Single`, `CDbl` converts a `Double` even if
///   nothing was computed, and `CDate` converts a floating value to `Double`
///   first.
fn lower_convert_operand(
    ctx: &LowerCtx,
    target: &VbaType,
    arg: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    const BOOLEAN: u16 = 3;
    const BYTE: u16 = 5;
    const INTEGER: u16 = 6;
    const SINGLE: u16 = 10;
    const DOUBLE: u16 = 11;
    const DATE: u16 = 12;
    const CURRENCY: u16 = 13;
    const VARIANT: u16 = 15;
    let source_type = ctx.module.types.get(&arg.0).ok_or(LowerErrorKind::UnsupportedType)?;
    let source = conversion_tag(source_type).ok_or(LowerErrorKind::UnsupportedType)?;
    let target = conversion_tag(target).ok_or(LowerErrorKind::UnsupportedType)?;
    // `CVar` makes its value in a temporary `Variant`, which is not produced here.
    if target == VARIANT {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let root = lower_expr_coerced(ctx, arg, expr_arena, arena, None)?;
    if let Some(folded) = fold_conversion(source, root, target, arena)? {
        return Ok(folded);
    }
    Ok(match (source, target) {
        (SINGLE, SINGLE) => round_single(ctx, arg, root, expr_arena, arena)?,
        (DATE, DOUBLE) | (BOOLEAN, BYTE) => coerce::conversion(source, root, target, arena),
        (_, SINGLE | DOUBLE) => explicit_conversion(source, root, target, arena),
        (VARIANT, _) => explicit_conversion(source, root, target, arena),
        (SINGLE | DOUBLE | CURRENCY, DATE) => {
            let floating = explicit_conversion(source, root, DOUBLE, arena);
            coerce::conversion(DOUBLE, floating, DATE, arena)
        }
        // A `Byte` is made from a date by way of `Integer`.
        (DATE, BYTE) => {
            let whole = coerce::conversion(source, root, INTEGER, arena);
            coerce::conversion(INTEGER, whole, target, arena)
        }
        _ => convert(source, root, target, arena)?,
    })
}

/// The node of a conversion that only a conversion function makes: target type
/// in the node, the operand in word 4 and the operand's type in word 5.
fn explicit_conversion(source: u16, root: NodeRef, target: u16, arena: &mut NodeArena) -> NodeRef {
    arena.alloc(NodeArena::node(0x7c, target, root.0, u32::from(source), 0, 0))
}

/// `CSng` of a `Single`. A computed value is rounded to `Single` precision.
fn round_single(
    ctx: &LowerCtx,
    arg: NodeId,
    root: NodeRef,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    const SINGLE: u16 = 10;
    if coerce::computed_float(ctx, arg, root, expr_arena, arena)? {
        Ok(coerce::conversion(SINGLE, root, SINGLE, arena))
    } else {
        Ok(root)
    }
}

pub(super) fn unparenthesized(mut id: NodeId, expr_arena: &ExprArena) -> NodeId {
    while let ExprNode::Paren { inner } = expr_arena.get(id) {
        id = *inner;
    }
    id
}

/// The result of a conversion function on a constant that needs no instruction:
/// the constant itself if it already has the type (a `Double` is converted even
/// so), or the constant in its new type.
fn fold_conversion(
    source: u16,
    root: NodeRef,
    target: u16,
    arena: &mut NodeArena,
) -> Result<Option<NodeRef>, LowerErrorKind> {
    const BOOLEAN: u16 = 3;
    const BYTE: u16 = 5;
    const INTEGER: u16 = 6;
    const LONG: u16 = 8;
    const SINGLE: u16 = 10;
    const DOUBLE: u16 = 11;
    const DATE: u16 = 12;
    const CURRENCY: u16 = 13;
    let raw = *arena.get(root);
    match (raw.opcode(), source, target) {
        (1, BOOLEAN, BOOLEAN)
        | (1, BYTE, BYTE)
        | (1, INTEGER, INTEGER)
        | (1, LONG, LONG)
        | (2, CURRENCY, CURRENCY)
        | (3, SINGLE, SINGLE)
        | (3, DATE, DATE) => Ok(Some(root)),
        // `True` is the `Byte` 255.
        (1, BOOLEAN, BYTE) => {
            Ok(Some(arena.alloc(NodeArena::node(1, BYTE, raw.w[4] & 0xff, 0, 0, 0))))
        }
        (1, BOOLEAN, INTEGER) => Ok(Some(root)),
        (1, INTEGER, LONG) | (1, BYTE | INTEGER | LONG, BOOLEAN) | (3, DATE, DOUBLE) => {
            convert(source, root, target, arena).map(Some)
        }
        _ => Ok(None),
    }
}

/// Dedicated-opcode unary intrinsic → node 0x7d (kind in w[5]); the opcode is
/// selected by the argument type at emit time. The node's type tag is the
/// intrinsic's result type.
fn lower_unary_operand(
    ctx: &LowerCtx,
    node_id: NodeId,
    k: UnaryIntrinsic,
    arg: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let result = recorded_type_tag(ctx, node_id).ok_or(LowerErrorKind::UnsupportedType)?;
    let arg_type = ctx.module.types.get(&arg.0).ok_or(LowerErrorKind::Unresolved)?;
    if k == UnaryIntrinsic::Len && *arg_type == VbaType::String {
        if let Some([kept]) = super::condition::kept_string_operands(ctx, [arg], expr_arena, arena)? {
            return Ok(arena.alloc(NodeArena::node(0x7d, result, kept.0, k as u32, 0, 0)));
        }
    }
    let root = lower_expr_coerced(ctx, arg, expr_arena, arena, None)?;
    let node = |arena: &mut NodeArena, value: NodeRef| {
        arena.alloc(NodeArena::node(0x7d, result, value.0, k as u32, 0, 0))
    };
    if k == UnaryIntrinsic::Len {
        if *arg_type != VbaType::String {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        return Ok(node(arena, root));
    }
    // The type the function computes in.
    use VbaType as T;
    let operand_type = match (k, arg_type) {
        (UnaryIntrinsic::Sgn, T::Byte | T::Boolean) | (_, T::Boolean) => T::Integer,
        (UnaryIntrinsic::Sgn, T::Date) | (_, T::String) => T::Double,
        (_, T::Byte | T::Integer | T::Long | T::Single | T::Double | T::Currency | T::Date) => {
            arg_type.clone()
        }
        // A `Variant` result needs a temporary, and an object its default
        // member.
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let source = conversion_tag(arg_type).ok_or(LowerErrorKind::UnsupportedType)?;
    let target = conversion_tag(&operand_type).ok_or(LowerErrorKind::UnsupportedType)?;
    let value = convert(source, root, target, arena)?;
    Ok(match (k, &operand_type) {
        // The whole part of a whole number is the number, as is the absolute
        // value of a `Byte`.
        (UnaryIntrinsic::Int | UnaryIntrinsic::Fix, T::Byte | T::Integer | T::Long)
        | (UnaryIntrinsic::Abs, T::Byte) => value,
        (UnaryIntrinsic::Abs, T::Integer | T::Long) => {
            let folded = whole_constant(arena, value)
                .and_then(|v| whole_literal(v.abs(), result, arena));
            folded.unwrap_or_else(|| node(arena, value))
        }
        (UnaryIntrinsic::Sgn, T::Integer | T::Long) => {
            let folded = whole_constant(arena, value)
                .and_then(|v| whole_literal(v.signum(), result, arena));
            folded.unwrap_or_else(|| node(arena, value))
        }
        _ => node(arena, value),
    })
}

/// Single-argument numeric-result runtime call (Asc/Sqr/Val): the argument is
/// size-loaded, then a runtime call whose opcode follows the result type
/// (Integer 0x0b, Double 0x0a) with the function's constant-table index and the
/// argument bytes. Result left on the stack (blob node 0x7e). The argument must be a
/// local variable.
fn lower_runtime_numeric_operand(
    ctx: &LowerCtx,
    ret: &VbaType,
    arg: NodeId,
    callee: Constant,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let ret_tag = vba_type_to_node_tag(ret).ok_or(LowerErrorKind::UnsupportedType)?;
    let opcode: u8 = match ret_tag {
        6 => 0x0b,
        0xb => 0x0a,
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let off = arg_var_offset(ctx, arg).ok_or(LowerErrorKind::UnsupportedNode)?;
    let arg_ty = ctx.module.types.get(&arg.0).ok_or(LowerErrorKind::UnsupportedType)?;
    // TODO(not implemented): `static_var_size` silently returns `4`
    // for UDT/Array (its fallback arm), which is wrong for both —
    // gate explicitly rather than let a malformed/edge-case argument
    // (e.g. `Asc(someUdt)`) silently emit a wrong-sized load.
    if matches!(arg_ty, VbaType::UserDefined(_) | VbaType::Array(_)) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let mut bytes = Code::new();
    emit_sized_value_load(static_var_size(arg_ty), off, &mut bytes);
    bytes.push(opcode);
    bytes.push_constant(callee);
    bytes.extend_from_slice(&call_arg_bytes(arg_ty).to_le_bytes());
    let blob = arena.alloc_code(&bytes);
    Ok(arena.alloc(NodeArena::node(0x7e, ret_tag, blob, bytes.len() as u32, 0, 0)))
}

pub(super) fn lower_lit(lit: &AstLit, arena: &mut NodeArena) -> Result<NodeRef, LowerErrorKind> {
    match lit {
        AstLit::Int(v) => Ok(arena.alloc(NodeArena::node(1, 6, *v as u32, 0, 0, 0))),
        AstLit::Long(v) => Ok(arena.alloc(NodeArena::node(1, 8, *v as u32, 0, 0, 0))),
        AstLit::Bool(v) => {
            let val: u32 = if *v { (-1i32) as u32 } else { 0 };
            Ok(arena.alloc(NodeArena::node(1, 6, val, 0, 0, 0)))
        }
        // A floating-point node holds its value as a `Double` whatever its type.
        AstLit::Single(v) => {
            let bits = f64::from(*v).to_bits();
            Ok(arena.alloc(NodeArena::node(3, 10, bits as u32, (bits >> 32) as u32, 0, 0)))
        }
        AstLit::Double(v) => {
            let bits = v.to_bits();
            Ok(arena.alloc(NodeArena::node(3, 11, bits as u32, (bits >> 32) as u32, 0, 0)))
        }
        AstLit::Currency(v) => {
            let bits = *v as u64;
            Ok(arena.alloc(NodeArena::node(2, 0, bits as u32, (bits >> 32) as u32, 0, 0)))
        }
        // A Date literal is the floating-point literal of its serial number.
        AstLit::Date(v) => {
            let bits = v.to_bits();
            Ok(arena.alloc(NodeArena::node(3, 0xc, bits as u32, (bits >> 32) as u32, 0, 0)))
        }
        _ => Err(LowerErrorKind::UnsupportedNode),
    }
}

/// Like `lower_lit` but promotes an integer literal to `coerce_tag` when the
/// context type is a wider *integer* type (e.g. an integer literal in a Long
/// expression is pushed directly as Long). Promotion to a floating-point or
/// Currency context is *not* done in place: VB6 pushes the integer literal in its
/// natural type and emits a runtime conversion (handled by the operand/assignment
/// coercion), so for those targets the literal keeps its natural type here.
pub(super) fn lower_lit_coerced(
    lit: &AstLit,
    coerce_tag: Option<u16>,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    match coerce_tag {
        // Integer tags: Byte=5, Integer=6, Long=8.
        Some(tag @ (5 | 6 | 8)) => match lit {
            AstLit::Int(v) => Ok(arena.alloc(NodeArena::node(1, tag, *v as u32, 0, 0, 0))),
            _ => lower_lit(lit, arena),
        },
        _ => lower_lit(lit, arena),
    }
}

pub(super) fn lower_name_ref(
    ctx: &LowerCtx,
    node_id: NodeId,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let resolution = ctx
        .module
        .resolutions
        .get(&node_id.0)
        .ok_or(LowerErrorKind::Unresolved)?;

    // A `Variant` variable's value is the variable itself: what takes it is
    // given its address.
    if let Some(slot) = variant_variable_place(ctx, resolution) {
        return Ok(variant_variable(ctx, slot, arena));
    }
    if let Some(value) = static_variant(ctx, resolution, arena) {
        return Ok(value);
    }
    match resolution {
        NameResolution::Local { local_idx, .. } => lower_local_ref(ctx, *local_idx, arena),
        NameResolution::Param { param_idx, .. } => lower_param_ref(ctx, *param_idx, arena),
        res if ctx.module_variable(res).is_some() => lower_module_var_ref(ctx, res, arena),
        // A name that resolves to a project-level entity (a module, the
        // project, a library or a library member, a control or a type field)
        // has no lowering here.
        res if is_project_level(res) => Err(LowerErrorKind::UnsupportedNode),
        _ => Err(LowerErrorKind::Unresolved),
    }
}

/// Where the `Variant` variable is that `resolution` names, if it names one
/// that is not a constant or a whole array.
fn variant_variable_place(ctx: &LowerCtx, resolution: &NameResolution) -> Option<Slot> {
    let array = match resolution {
        NameResolution::Local { local_idx, .. } => ctx.proc.locals[*local_idx].array_dims.is_some(),
        NameResolution::Param { param_idx, .. } => ctx.proc.params[*param_idx].flags.is_array,
        other => ctx.module_variable(other)?.0.array_dims.is_some(),
    };
    if array {
        return None;
    }
    let (slot, ty) = variable_slot(ctx, resolution).ok()?;
    (*ty == VbaType::Variant).then_some(slot)
}

/// The value of a `Static` `Variant` variable: its address in the procedure's
/// static data.
fn static_variant(ctx: &LowerCtx, resolution: &NameResolution, arena: &mut NodeArena) -> Option<NodeRef> {
    let NameResolution::Local { local_idx, .. } = *resolution else {
        return None;
    };
    let local = &ctx.proc.locals[local_idx];
    if !local.is_static || local.is_const || local.array_dims.is_some() || local.vba_type != VbaType::Variant {
        return None;
    }
    let mut address = Code::new();
    emit_static_access(ctx, &mut address, &[0x06], ctx.static_offsets[local_idx]);
    let blob = arena.alloc_code(&address);
    Some(arena.alloc(NodeArena::node(0x7e, 0xf, blob, address.len() as u32, 0, 0)))
}

/// Fold a `Const` to its literal value at the use site (it has no storage).
/// Integer-valued consts emit an integer literal node in the declared type.
/// Non-integer consts (String/Double/etc.) fold the carried literal directly:
/// a String pushes its constant-table entry, every other literal lowers in its own type.
fn fold_const_ref(
    var: &BoundVar,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let literal = match (var.const_value, &var.const_lit) {
        (Some(v), _) => AstLit::Long(i32::try_from(v).map_err(|_| LowerErrorKind::UnsupportedType)?),
        (None, Some(literal)) => literal.clone(),
        (None, None) => return Err(LowerErrorKind::UnsupportedType),
    };
    typed_constant(&literal, &var.vba_type, arena)
}

/// The constant of type `ty` with the value of `literal`. A value the type
/// would have to round, or cannot hold, is not converted here.
pub(super) fn typed_constant(
    literal: &AstLit,
    ty: &VbaType,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    const REFUSED: LowerErrorKind = LowerErrorKind::UnsupportedType;
    /// `Currency` holds ten-thousandths.
    const SCALE: f64 = 10_000.0;
    if let AstLit::Str(s) = literal {
        return match ty {
            VbaType::String => Ok(alloc_string_literal(s, arena)),
            _ => Err(REFUSED),
        };
    }
    let number = match *literal {
        AstLit::Int(v) | AstLit::Long(v) => f64::from(v),
        AstLit::Bool(v) => {
            if v {
                -1.0
            } else {
                0.0
            }
        }
        AstLit::Single(v) => f64::from(v),
        AstLit::Double(v) | AstLit::Date(v) => v,
        AstLit::Currency(v) => v as f64 / SCALE,
        AstLit::Str(_) | AstLit::Empty | AstLit::Null => return Err(REFUSED),
    };
    let whole = |arena: &mut NodeArena, tag: u16| {
        if number.fract() != 0.0 {
            return Err(REFUSED);
        }
        whole_literal(number as i64, tag, arena).ok_or(REFUSED)
    };
    let converted = match ty {
        VbaType::Byte => return whole(arena, 5),
        VbaType::Integer => return whole(arena, 6),
        VbaType::Long => return whole(arena, 8),
        VbaType::Boolean => AstLit::Bool(number != 0.0),
        VbaType::Single => AstLit::Single(number as f32),
        VbaType::Double => AstLit::Double(number),
        VbaType::Date => AstLit::Date(number),
        VbaType::Currency => match *literal {
            AstLit::Currency(v) => AstLit::Currency(v),
            _ => {
                let scaled = number * SCALE;
                if scaled.fract() != 0.0 || scaled.abs() >= i64::MAX as f64 {
                    return Err(REFUSED);
                }
                AstLit::Currency(scaled as i64)
            }
        },
        _ => return Err(REFUSED),
    };
    lower_lit(&converted, arena)
}

fn lower_local_ref(
    ctx: &LowerCtx,
    local_idx: usize,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let local = &ctx.proc.locals[local_idx];
    // A `Const` is folded to its literal value at the use site (it has no
    // frame slot).
    if local.is_const {
        return fold_const_ref(local, arena);
    }
    // Fixed-length strings (`As String * n`) copy via a length-aware
    // sequence (address + 0x33<len> + move), not the plain BSTR load; reading
    // one as a plain value is not implemented.
    if local.fixed_string_len.is_some() {
        return Err(LowerErrorKind::UnsupportedType);
    }
    // A Static local is read from the procedure's static block: synthetic
    // node 0x7b carries the module descriptor (low 16 of w[4]) and the
    // static offset (high 16); the load opcode follows from the type tag.
    if local.is_static {
        if static_load_op(&local.vba_type).is_none() {
            return Err(LowerErrorKind::UnsupportedType);
        }
        let tag = vba_type_to_node_tag(&local.vba_type).ok_or(LowerErrorKind::UnsupportedType)?;
        let off = ctx.static_offsets[local_idx] as u32;
        let packed = (ctx.module_desc as u32) | (off << 16);
        return Ok(arena.alloc(NodeArena::node(0x7b, tag, packed, 0, 0, 0)));
    }
    let ty = &local.vba_type;
    let slot = ctx.local_slot(local_idx)?;
    let tag = vba_type_to_node_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?;
    let lctx = load_store_ctx(ty).ok_or(LowerErrorKind::UnsupportedType)?;
    Ok(build_frame_load_node(arena, 0x74, tag, lctx, slot.frame_offset))
}

fn lower_param_ref(
    ctx: &LowerCtx,
    param_idx: usize,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let ty = ctx.param_type(param_idx);
    let slot = &ctx.param_slots[param_idx];
    let tag = vba_type_to_node_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?;
    let lctx = load_store_ctx(ty).ok_or(LowerErrorKind::UnsupportedType)?;
    let opcode = if slot.byref { 0x75u16 } else { 0x74u16 };
    Ok(build_frame_load_node(arena, opcode, tag, lctx, slot.frame_offset))
}

fn lower_module_var_ref(
    ctx: &LowerCtx,
    resolution: &NameResolution,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    // A module-level `Const` is folded to its literal value at the use
    // site, exactly like a procedure-level `Const` — it has no storage.
    let (mv, home) = ctx.module_variable(resolution).ok_or(LowerErrorKind::Unresolved)?;
    if mv.is_const {
        return fold_const_ref(mv, arena);
    }
    // A fixed-length string is not read by the plain String load.
    if mv.fixed_string_len.is_some() {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let lctx = load_store_ctx(&mv.vba_type).ok_or(LowerErrorKind::UnsupportedType)?;
    Ok(match home {
        Home::Own(idx) => {
            build_global_load_node(arena, lctx, ctx.module_desc, ctx.global_offset(idx)?)
        }
        Home::Imported { module, var } => {
            let id = arena.alloc_constant(Constant::ModuleVariable { module, var_idx: var });
            arena.alloc(NodeArena::node(0x7a, 0, id, lctx as u32, 0, 0))
        }
    })
}

/// True for the resolution kinds that name something outside the module's own
/// locals, parameters, variables and procedures: a project module, the
/// project, an external library or one of its members, a control, or a field
/// of a user-defined type in another module.
pub(super) fn is_project_level(res: &NameResolution) -> bool {
    use vb6_sema::sema::ExternalDecl;
    match res {
        NameResolution::Module(_)
        | NameResolution::Project
        | NameResolution::Library(_)
        | NameResolution::LibraryType { .. }
        | NameResolution::LibraryMember { .. } => true,
        NameResolution::External { decl, .. } => {
            matches!(decl, ExternalDecl::TypeMember { .. } | ExternalDecl::Control(_))
        }
        _ => false,
    }
}

/// The variable whose record a field access names.
enum RecordHolder {
    /// A variable of another standard module.
    Imported { module: usize, var: usize },
    Local(usize),
    Param(usize),
    /// A variable of this module, by its place in the module's data.
    Module(u16),
}

/// A resolved `t.X` field reference: everything both the read path
/// ([`lower_udt_field_access`]) and the assignment-LHS store path
/// (`lower_udt_field_store` in `lower::assign`) need to build the `0x60`
/// reference node and the `Emitter`'s `SymbolContext`.
pub(super) struct UdtFieldRef {
    /// The records-heap context the resolver needs to classify the field
    /// (built the same way a real `Type...End Type` field's declaration
    /// would be — see `crate::decl::build_property_slot_scalar`).
    pub sym: crate::emit::SymbolContext,
    /// Where the field is stored: in the frame for a local record, behind the
    /// parameter's pointer for a record parameter, in the module's data for a
    /// module-level record.
    pub slot: Slot,
    /// The field's frame size — feeds the `0x60` node's size descriptor,
    /// which only drives `init_expr_descriptor`'s kind selection.
    pub field_size: i16,
    /// The field's node type tag (`vba_type_to_node_tag`), e.g. `8` for Long.
    pub type_tag: u16,
    /// The field's declared type.
    pub vba_type: VbaType,
}

/// Resolve `base.member` to where the field is and a `SymbolContext`
/// classifying it, for a record variable `base`: a local, a parameter or a
/// variable of this module.
///
/// A field of another module's variable, of a record inside a record and of
/// anything else is not implemented.
pub(super) fn resolve_udt_field(
    ctx: &LowerCtx,
    access_id: NodeId,
    base: NodeId,
    member: u32,
) -> Result<UdtFieldRef, LowerErrorKind> {
    let resolution = ctx.module.resolutions.get(&base.0).ok_or(LowerErrorKind::Unresolved)?;
    let (holder, base_type) = match resolution {
        NameResolution::Local { local_idx, .. } => {
            (RecordHolder::Local(*local_idx), ctx.local_type(*local_idx))
        }
        NameResolution::Param { param_idx, .. } => {
            (RecordHolder::Param(*param_idx), ctx.param_type(*param_idx))
        }
        other => match ctx.module_variable(other) {
            Some((var, Home::Own(idx))) if !var.is_const => {
                (RecordHolder::Module(ctx.global_offset(idx)?), &var.vba_type)
            }
            Some((var, Home::Imported { module, var: var_idx })) if !var.is_const => {
                (RecordHolder::Imported { module, var: var_idx }, &var.vba_type)
            }
            _ => return Err(LowerErrorKind::UnsupportedNode),
        },
    };
    let VbaType::UserDefined(type_sym) = base_type else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    // The type's name is one of the module that declares the variable.
    let declaring = match holder {
        RecordHolder::Imported { module, .. } => {
            ctx.project.get(module).copied().flatten().ok_or(LowerErrorKind::Unresolved)?
        }
        _ => ctx.module,
    };
    let NamedType::Record { home, decl } = named_type(declaring, ctx.project, *type_sym)? else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    // Another module's member names are not this module's, so the binding of
    // the access says which member it is.
    let field_index = match ctx.module.resolutions.get(&access_id.0) {
        Some(&NameResolution::External {
            decl: ExternalDecl::TypeMember { member_idx, .. },
            ..
        }) => Some(member_idx),
        _ if std::ptr::eq(home, ctx.module) => {
            decl.members.iter().position(|m| m.sym_id == member)
        }
        _ => None,
    }
    .filter(|&index| index < decl.members.len())
    .ok_or(LowerErrorKind::Unresolved)?;
    // The binding does not tell an `Object` field of another module's record
    // from a `Variant` one, which the code around the access needs to know.
    if ctx.module.types.get(&access_id.0) != Some(&decl.members[field_index].vba_type) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    // A fixed-length string field holds its characters in the record, not a
    // reference to them.
    if decl.members[field_index].fixed_string_len.is_some() {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let type_tag = vba_type_to_node_tag(&decl.members[field_index].vba_type)
        .ok_or(LowerErrorKind::UnsupportedType)?;

    let mut record_variable = None;
    let (slot, field_size, pointer) = match holder {
        RecordHolder::Imported { module, var } => {
            let layout = record_layout(declaring, ctx.project, *type_sym)?;
            let (offset, size) = layout.fields[field_index];
            record_variable = Some(Constant::ModuleVariable { module, var_idx: var });
            (Slot::ImportedMember { module, var, offset }, size, None)
        }
        RecordHolder::Local(local_idx) => {
            let udt = ctx.local_udt(local_idx).ok_or(LowerErrorKind::UnsupportedNode)?;
            let offset = udt.field_offset(field_index);
            (Slot::Frame(offset), udt.field_size(field_index), None)
        }
        RecordHolder::Param(param_idx) => {
            let record = ctx.param_slots[param_idx].frame_offset;
            let layout = record_layout(ctx.module, ctx.project, *type_sym)?;
            let (offset, size) = layout.fields[field_index];
            (Slot::Member { record, offset }, size, Some(record as u16))
        }
        RecordHolder::Module(start) => {
            let layout = record_layout(ctx.module, ctx.project, *type_sym)?;
            let (offset, size) = layout.fields[field_index];
            (Slot::Module(start + offset), size, Some(ctx.module_desc))
        }
    };

    // Build the field's declaration records: a scratch method record that only
    // gives the field's property record somewhere to link under, plus the property
    // record itself.
    let mut heap = crate::heap::HeapContext::new(true, false);
    let parent = heap
        .allocate_method_bag()
        .map_err(|_| LowerErrorKind::UnsupportedNode)?;
    let mut tail = crate::heap::NIL;
    let field_rec =
        crate::decl::build_property_slot_scalar(&mut heap, type_tag, 0, parent, &mut tail)
            .map_err(|_| LowerErrorKind::UnsupportedNode)?;

    // The binder-supplied (kind, byref) fixed to the plain-scalar convention
    // already proven (unit-tested in resolver_tests/emit_tests) to resolve a
    // property-bag scalar record to a local-style (kind 1/2) descriptor.
    let sym = crate::emit::SymbolContext {
        heap: heap.mem,
        member_off: field_rec as usize,
        context_flags: 0,
        binding: Some((4, 0)),
        pointer,
        record_variable,
    };

    let vba_type = decl.members[field_index].vba_type.clone();
    Ok(UdtFieldRef { sym, slot, field_size, type_tag, vba_type })
}

/// Lower `t.X` (read position): a `0x60` reference node whose `word[7]`
/// carries the field's combined resolved frame offset directly. No qualifier
/// sub-node is built (`word[4]` stays 0): the offset is already resolved.
///
/// The arena records which field the node refers to.
pub(super) fn lower_udt_field_access(
    ctx: &LowerCtx,
    access_id: NodeId,
    base: NodeId,
    member: u32,
    bang: bool,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    if bang {
        // `!` (bang/default-member) access is a late-bound Object/Recordset
        // path, not applicable to a plain UDT — out of scope.
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let field = resolve_udt_field(ctx, access_id, base, member)?;
    let size_desc = arena.alloc(NodeArena::node(4, 0, field.field_size as u32, 0, 0, 0));
    // The offset is from the frame, from the record the pointer names, or from
    // the start of the module's data.
    let offset = match field.slot {
        Slot::Frame(offset) => offset as u32,
        Slot::Member { offset, .. }
        | Slot::Module(offset)
        | Slot::ImportedMember { offset, .. } => u32::from(offset),
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    let mut n = NodeArena::node(0x60, field.type_tag, 0, 0, 0, offset);
    n.w[5] = size_desc.0;
    let node = arena.alloc(n);
    arena.set_member_symbol(node, field.sym);
    Ok(node)
}

/// A resolved class-instance field/property reference: everything the
/// vtable-dispatch (`0x24` resolve-object / `0x0d` call) emission needs.
pub(super) struct ClassFieldRef {
    /// The class-instance local's own frame offset (its object-reference
    /// slot — LdAddr'd before every vtable call).
    pub obj_offset: i16,
    /// The class-instance local's declared class symbol — the object-resolve
    /// opcode (`0x24`) takes a class-const-table index (its own lazy-New
    /// fallback, same mechanism as `New`/`0x56`; see `ClassConstKind::Create`)
    /// as its operand, not always 0 (a
    /// string literal pushed earlier in the same statement already claimed
    /// index 0, so the class resolve gets index 1) — never hardcode it.
    pub class_sym: u32,
    /// Vtable byte offset of the Property Get accessor, when present.
    pub get_slot: Option<u16>,
    /// Vtable byte offset of the Property Let accessor, when present.
    pub let_slot: Option<u16>,
    /// Vtable byte offset of the Property Set accessor, when present.
    pub set_slot: Option<u16>,
    /// The field's/property's node type tag (`vba_type_to_node_tag`). `None` for
    /// types with no node tag - fine for `Set`, which never numerically coerces its
    /// value; Get/Let callers require it.
    pub type_tag: Option<u16>,
    /// The tag a value is converted to before it is stored.
    pub conv_tag: Option<u16>,
    /// The field's/property's `load_store_ctx` — selects the Get-temp's
    /// read-back opcode from `RT_LOAD_BY_CTX` (distinct per type: `Long` reads its
    /// temp back with `0x6c`, `Double` with `0x6f`). `None` for a type with no simple
    /// load (matches `crate::bridge::load_store_ctx`).
    pub load_ctx: Option<usize>,
    /// The field's/property's FRAME type-context (`crate::bridge::type_ctx`)
    /// — selects which class-member scratch REGION (`decl::ClassMemberRegion`)
    /// this access's temp lives in. NOT the same index space as `load_ctx`
    /// (they coincide for every type except `String`: frame ctx 5 vs. load
    /// ctx 8) — see `ClassMemberRegion`'s doc comment for why a region is
    /// per-type-context, not a single proc-wide shared slot.
    pub frame_ctx: Option<usize>,
    /// `true` for a `String`-typed field/property — its Get-temp read-back
    /// uses a DIFFERENT mechanism than every other type: opcode `0x3e`
    /// (steal: push the temp's BSTR pointer and zero the temp slot, so no
    /// separate release is needed), not a plain `RT_LOAD_BY_CTX` load — and
    /// the assignment that consumes it must use the move-store `0x31`, not a
    /// refcounted copy-store.
    pub is_string: bool,
    /// `true` for an `Object`-typed field/property — its Get-temp read-back
    /// uses opcode `0x51` (a distinct plain 4-byte pointer read, NOT the
    /// `0x6c` `RT_LOAD_BY_CTX[0]` entry used to load an ordinary Object
    /// variable) and the assignment that consumes it is the refcounted
    /// move-store `0x19`, not a plain typed store.
    pub is_object: bool,
    /// `true` for a `Double`-typed field/property: its Property-Let staging
    /// uses the floating-point store `0xfd 0xc9` (pop the Double, store it at the
    /// temp offset with an overflow check) instead of the plain
    /// top-of-eval-stack store `0x59` every other supported type uses.
    pub is_double: bool,
    /// `true` for an explicit `Property Get`/`Let` member; `false` for a
    /// plain Public field. A property's Let call stages its argument into a
    /// temp frame slot first (`0x59 <offset>`) — a field's store does not.
    pub is_property: bool,
}

/// The frame offset and class symbol of the class-instance local that `base` names. The class
/// table is only consulted to confirm `base` is a known class instance; the member slots
/// themselves come from `class_member_slots`.
pub(super) fn class_instance_local(
    ctx: &LowerCtx,
    base: NodeId,
) -> Result<(i16, u32), LowerErrorKind> {
    let local_idx = match ctx.module.resolutions.get(&base.0) {
        Some(NameResolution::Local { local_idx, .. }) => *local_idx,
        Some(_) => return Err(LowerErrorKind::UnsupportedNode),
        None => return Err(LowerErrorKind::Unresolved),
    };
    ctx.local_class(local_idx).ok_or(LowerErrorKind::UnsupportedNode)?;
    let obj_offset = ctx.local_slot(local_idx)?.frame_offset;
    let class_sym = match ctx.local_type(local_idx) {
        VbaType::UserDefined(sym) => *sym,
        _ => return Err(LowerErrorKind::UnsupportedNode),
    };
    Ok((obj_offset, class_sym))
}

/// Resolve `base.<member>` for a plain local class-instance base (`Dim o As
/// New ClassName`), given `access_id` — the `MemberAccess` expression node's
/// OWN id (not `member`'s sym_id, which repeats across every occurrence of
/// that name in source). Codegen has no scanner/interner to turn a sym_id
/// back into text, so it never compares member names itself: sema resolves
/// each access SITE individually (by walking the class's ordered member list
/// and assigning slot widths — ordinary name comparison, but done once, ahead
/// of time, where a scanner is available) and hands codegen the final byte
/// offsets directly via `BoundModule::class_member_slots`, keyed by
/// `access_id.0`. See `ResolvedClassMember` and `resolve_class_member_slots`
/// for the assignment rule: from the IDispatch prefix base `0x1c` at stride 4,
/// each scalar field takes 2 slots (Get/Let), an object field 3 (Get/Let/Set),
/// declaration order.
pub(super) fn resolve_class_field(
    ctx: &LowerCtx,
    base: NodeId,
    access_id: NodeId,
) -> Result<ClassFieldRef, LowerErrorKind> {
    let (obj_offset, class_sym) = class_instance_local(ctx, base)?;
    let resolved = ctx
        .module
        .class_member_slots
        .get(&access_id.0)
        .ok_or(LowerErrorKind::Unresolved)?;
    let member_ty = ctx
        .module
        .types
        .get(&access_id.0)
        .ok_or(LowerErrorKind::Unresolved)?;
    let type_tag = vba_type_to_node_tag(member_ty);
    let load_ctx = crate::bridge::load_store_ctx(member_ty);
    let frame_ctx = crate::bridge::type_ctx(member_ty);
    let is_string = matches!(member_ty, VbaType::String);
    let is_object = matches!(member_ty, VbaType::Object);
    let is_double = matches!(member_ty, VbaType::Double);
    Ok(ClassFieldRef {
        obj_offset,
        class_sym,
        get_slot: resolved.get_slot,
        let_slot: resolved.let_slot,
        set_slot: resolved.set_slot,
        type_tag,
        conv_tag: conversion_tag(member_ty),
        load_ctx,
        frame_ctx,
        is_string,
        is_object,
        is_double,
        is_property: resolved.is_property,
    })
}

/// Lower `o.F` (read position): the vtable-dispatch Property-Get idiom —
/// `LdAddr(out-temp)`, `LdAddr(o)`, resolve-object (`0x24`, module index 0),
/// vtable-call (`0x0d`) at the field's Get slot, then load the temp as the
/// expression's value. The bytes are pre-built here (`NodeArena`'s per-node
/// dispatch has no shape for "several fixed instructions then a value") and
/// wrapped in a synthetic `0x7e` blob node, the same mechanism used for
/// pre-emitted call sequences.
pub(super) fn lower_class_field_get(
    ctx: &LowerCtx,
    base: NodeId,
    access_id: NodeId,
    bang: bool,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    if bang {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let field = resolve_class_field(ctx, base, access_id)?;
    // A `String` read that is not handed on to a `String` variable stays in
    // its temporary, which the statement releases when it is done. Only a
    // statement that does so takes one.
    let mut released = ctx.released_strings.borrow_mut();
    let taken_over = ctx.string_receiver.get() == Some(access_id);
    if field.is_string && !taken_over && released.is_none() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let get_slot = field.get_slot.ok_or(LowerErrorKind::UnsupportedNode)?;
    let type_tag = field.type_tag.ok_or(LowerErrorKind::UnsupportedType)?;
    // `0x3e` (String steal-load) and `0x51` (Object plain-pointer read) have
    // no `RT_LOAD_BY_CTX` entry — each is a structurally distinct opcode from
    // the type's ordinary variable load (see `ClassFieldRef::is_string`/
    // `is_object`), not a missing table row.
    let load_opcode = if field.is_string && !taken_over {
        0x6c
    } else if field.is_string {
        0x3e
    } else if field.is_object {
        0x51
    } else {
        let load_ctx = field.load_ctx.ok_or(LowerErrorKind::UnsupportedType)?;
        let op = *crate::tables::RT_LOAD_BY_CTX.get(load_ctx).ok_or(LowerErrorKind::UnsupportedType)?;
        if op == 0 {
            return Err(LowerErrorKind::UnsupportedType);
        }
        op
    };
    let frame_ctx = field.frame_ctx.ok_or(LowerErrorKind::UnsupportedType)?;
    let temp_offset = ctx.take_temp(frame_ctx, true);
    if let (true, false, Some(temps)) = (field.is_string, taken_over, released.as_mut()) {
        temps.push(temp_offset);
    }

    let mut bytes = Code::new();
    bytes.push(0x04);
    bytes.extend_from_slice(&(temp_offset as u16).to_le_bytes());
    bytes.push(0x04);
    bytes.extend_from_slice(&(field.obj_offset as u16).to_le_bytes());
    bytes.push(0x24);
    bytes.push_constant(Constant::ClassDescriptor(field.class_sym));
    bytes.push(0x0d);
    bytes.extend_from_slice(&get_slot.to_le_bytes());
    bytes.push_constant(Constant::Interface(field.class_sym));
    bytes.push(load_opcode);
    bytes.extend_from_slice(&(temp_offset as u16).to_le_bytes());

    let off = arena.alloc_code(&bytes);
    Ok(arena.alloc(NodeArena::node(0x7e, type_tag, off, bytes.len() as u32, 0, 0)))
}

/// Lower `o.F = v` (a class-field assignment) or `o.P = v` (a Property-Let
/// call): the vtable-dispatch idiom — emit the coerced value, then (for a
/// property only) stage it into an addressable temp (`0x59 <offset>`, the
/// `[EBP+offset]`, the same staging `Erase`'s in-place reinit uses), `LdAddr(o)`,
/// resolve-object (`0x24`), vtable-call (`0x0d`) at the Let slot. A plain field
/// store passes the value directly with no staging: there is no `0x59` between
/// the pushed value and `LdAddr(o)`, while a Property-Let has one.
pub(super) fn lower_class_field_store(
    ctx: &LowerCtx,
    base: NodeId,
    access_id: NodeId,
    bang: bool,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if bang {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let field = resolve_class_field(ctx, base, access_id)?;
    let let_slot = field.let_slot.ok_or(LowerErrorKind::UnsupportedNode)?;
    let conv_tag = field.conv_tag.ok_or(LowerErrorKind::UnsupportedType)?;

    let mut arena = NodeArena::new();
    let root = lower_expr(ctx, value_id, expr_arena, &mut arena)?;
    let root = coerce_assign_value(ctx, value_id, root, conv_tag, &mut arena)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(root, 2);
    out.append(&emitter.into_code());

    let staged_temp_offset = if field.is_property {
        let frame_ctx = field.frame_ctx.ok_or(LowerErrorKind::UnsupportedType)?;
        let temp_offset = ctx.take_temp(frame_ctx, true);
        if field.is_string {
            // A String Let argument is staged differently from every other supported
            // type: the pushed value is copy-stored (`0x43`, the same refcounted
            // assign-store as `Dim s As String: s = v`) into the temp, taking ownership
            // of the BSTR, and then the call passes the temp's address (`0x04`), not a
            // staged value.
            out.push(0x43);
            out.extend_from_slice(&(temp_offset as u16).to_le_bytes());
            out.push(0x04);
            out.extend_from_slice(&(temp_offset as u16).to_le_bytes());
        } else if field.is_double {
            out.push(0xfd);
            out.push(0xc9);
            out.extend_from_slice(&(temp_offset as u16).to_le_bytes());
        } else {
            out.push(0x59);
            out.extend_from_slice(&(temp_offset as u16).to_le_bytes());
        }
        Some(temp_offset)
    } else {
        None
    };

    out.push(0x04);
    out.extend_from_slice(&(field.obj_offset as u16).to_le_bytes());
    out.push(0x24);
    out.push_constant(Constant::ClassDescriptor(field.class_sym));
    out.push(0x0d);
    out.extend_from_slice(&let_slot.to_le_bytes());
    out.push_constant(Constant::Interface(field.class_sym));

    if field.is_string {
        if let Some(temp_offset) = staged_temp_offset {
            // The temp copy staged above was only needed to pass the argument
            // by address; the callee makes its own copy, so the caller's
            // copy must be explicitly released afterward (the same `0x2f
            // <offset>` single-temp-release opcode used for concat-chain cleanup).
            out.push(0x2f);
            out.extend_from_slice(&(temp_offset as u16).to_le_bytes());
        }
    }
    Ok(())
}

/// Lower `Set o.P = v` (an explicit `Property Set` call): the vtable-dispatch
/// idiom — emit the value, stage it into an addressable temp via the
/// refcounted Set-staging opcode (`fd 9c <offset>`, flag=0/no-addref, the same
/// for `Nothing` and a real object reference), then `LdAddr(o)`, resolve-object
/// (`0x24`), vtable-call (`0x0d`) at the Set slot, then release the staged
/// temp (`0x1a`, since `fd 9c` left it owning a reference). Unlike Let,
/// staging is unconditional here — a `Property Set` always takes its
/// argument by address for the runtime AddRef bookkeeping, never a plain
/// pushed value. Restricted to explicit `Property Set` members
/// (`is_property`); a plain object/Variant field's own synthesized Set accessor
/// is covered below.
pub(super) fn lower_class_field_set(
    ctx: &LowerCtx,
    base: NodeId,
    access_id: NodeId,
    bang: bool,
    value_id: NodeId,
    expr_arena: &ExprArena,
    out: &mut Code,
) -> Result<(), LowerErrorKind> {
    if bang {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let field = resolve_class_field(ctx, base, access_id)?;
    let set_slot = field.set_slot.ok_or(LowerErrorKind::UnsupportedNode)?;
    // A plain Public `Object`-typed FIELD's `Set` uses this SAME mechanism,
    // byte-identical apart from its own vtable slot (already correctly
    // resolved via `set_slot` — a field's Get/Let/Set trio is laid out the
    // same 3-slot way as a Property's, see `resolve_class_member_slots`) —
    // `field.is_property` does not gate this function (`Set o.Fld = y`, `Fld` a
    // plain `Public Fld As Object` field).
    //
    // `fd 9c` (flag=0) applies only to an Object-typed Set parameter (tag 0x16).
    // The final opcode differs per parameter type (a Variant parameter gives
    // `fd 63`), so a specific-class-typed or Variant-typed Set parameter is
    // rejected here instead of sharing Object's path.
    if field.type_tag != Some(0x16) {
        return Err(LowerErrorKind::UnsupportedType);
    }

    // A specific-class-typed `As New` source (`Dim y As New Class1`, not plain
    // `Object`) reads via the same lazy-fetch sequence as `Set o = otherObjLocal`
    // or a class-typed `ByVal` method argument (`04 <src>` LdAddr, `56 <create-idx>`
    // construct-if-null) - not the generic `lower_expr_coerced` pipeline, which
    // cannot coerce a `UserDefined`-typed variable into an `Object`-tagged node.
    if let Some((src_class, src_off, true)) = plain_object_local(ctx, value_id, expr_arena) {
        out.push(0x04);
        out.extend_from_slice(&src_off.to_le_bytes());
        out.push(0x56);
        out.push_constant(Constant::ClassDescriptor(src_class));
    } else {
        let mut arena = NodeArena::new();
        let root = lower_expr_coerced(ctx, value_id, expr_arena, &mut arena, field.type_tag)?;
        let mut emitter = Emitter::new(&arena);
        emitter.emit_expr(root, 2);
        out.append(&emitter.into_code());
    }

    // A Property Set argument is unconditionally `Object`-typed (checked
    // above), so its scratch region is always the `Object` frame context.
    let frame_ctx = field.frame_ctx.ok_or(LowerErrorKind::UnsupportedType)?;
    let temp_offset = ctx.take_temp(frame_ctx, true);
    out.push(0xfd);
    out.push(0x9c);
    out.extend_from_slice(&(temp_offset as u16).to_le_bytes());

    out.push(0x04);
    out.extend_from_slice(&(field.obj_offset as u16).to_le_bytes());
    out.push(0x24);
    out.push_constant(Constant::ClassDescriptor(field.class_sym));
    out.push(0x0d);
    out.extend_from_slice(&set_slot.to_le_bytes());
    out.push_constant(Constant::Interface(field.class_sym));

    // The staged temp holds an owned reference (`fd 9c` takes one), so unlike a
    // plain pushed value it must be released after the vtable call returns
    // (`1a <temp offset>`).
    out.push(0x1a);
    out.extend_from_slice(&(temp_offset as u16).to_le_bytes());
    Ok(())
}

/// Build a typed local/param load node (opcode 0x74 = ByVal, 0x75 = ByRef).
/// Node layout: w[4] = sym-child (frame offset in high 16 bits), w[5] = type_ctx.
pub(super) fn build_frame_load_node(
    arena: &mut NodeArena,
    opcode: u16,
    type_tag: u16,
    ctx: usize,
    frame_offset: i16,
) -> NodeRef {
    let sym = arena.alloc(NodeArena::node(0, 0, (frame_offset as u16 as u32) << 16, 0, 0, 0));
    arena.alloc(NodeArena::node(opcode, type_tag, sym.0, ctx as u32, 0, 0))
}

/// Build a module-global load node (opcode 0x77).
/// Node layout: w[4] = (module_desc | (field_offset << 16)), w[5] = type_ctx.
pub(super) fn build_global_load_node(
    arena: &mut NodeArena,
    ctx: usize,
    module_desc: u16,
    field_offset: u16,
) -> NodeRef {
    let packed = (module_desc as u32) | ((field_offset as u32) << 16);
    arena.alloc(NodeArena::node(0x77, 0, packed, ctx as u32, 0, 0))
}

/// The operation of a unary operator that has one.
pub(super) fn unary_node_opcode(op: UnOpKind) -> Option<u16> {
    match op {
        UnOpKind::Neg => Some(7),
        UnOpKind::Not => Some(6),
        UnOpKind::Pos => None,
    }
}

/// The value of `-` or `Not` on a whole-number constant, computed now. A
/// result that does not fit its type is left to run.
fn fold_unary(op: UnOpKind, operand: NodeRef, tag: u16, arena: &mut NodeArena) -> Option<NodeRef> {
    let value = whole_constant(arena, operand)?;
    let value = match op {
        UnOpKind::Neg => -value,
        UnOpKind::Not => !value,
        UnOpKind::Pos => return None,
    };
    whole_literal(value, tag, arena)
}

/// The value of a whole-number constant node.
pub(super) fn whole_constant(arena: &NodeArena, node: NodeRef) -> Option<i64> {
    let raw = arena.get(node);
    (raw.opcode() == 1).then_some(i64::from(raw.w[4] as i32))
}

/// A constant of the whole-number type `tag`, if `value` fits it.
pub(super) fn whole_literal(value: i64, tag: u16, arena: &mut NodeArena) -> Option<NodeRef> {
    let fits = match tag {
        5 => (0..=255).contains(&value),
        6 => i16::try_from(value).is_ok(),
        8 => i32::try_from(value).is_ok(),
        _ => false,
    };
    fits.then(|| arena.alloc(NodeArena::node(1, tag, value as u32, 0, 0, 0)))
}

/// The value of an operator on two whole-number constants, computed now. An
/// operator whose result does not fit its type, or that divides by zero, is
/// left to run. Constants of the other types are never combined here.
fn fold_constants(
    op: BinOpKind,
    lhs: NodeRef,
    rhs: NodeRef,
    result_tag: Option<u16>,
    arena: &mut NodeArena,
) -> Option<NodeRef> {
    let (a, b) = (whole_constant(arena, lhs)?, whole_constant(arena, rhs)?);
    let truth = |holds: bool| if holds { -1 } else { 0 };
    let comparison = is_comparison_op(op);
    let value: i64 = match op {
        BinOpKind::Add => a + b,
        BinOpKind::Sub => a - b,
        BinOpKind::Mul => a * b,
        BinOpKind::Mod if b != 0 => a % b,
        BinOpKind::IDiv if b != 0 => a / b,
        BinOpKind::Imp => !a | (a & b),
        BinOpKind::Eqv => !(a ^ b),
        BinOpKind::Or => a | b,
        BinOpKind::Xor => a ^ b,
        BinOpKind::And => a & b,
        BinOpKind::Eq => truth(a == b),
        BinOpKind::Ne => truth(a != b),
        BinOpKind::Le => truth(a <= b),
        BinOpKind::Ge => truth(a >= b),
        BinOpKind::Lt => truth(a < b),
        BinOpKind::Gt => truth(a > b),
        _ => return None,
    };
    // A comparison's result is a `Boolean`.
    let tag = if comparison { 6 } else { result_tag? };
    whole_literal(value, tag, arena)
}

/// The opcode of a node that joins two strings.
pub(super) fn join_opcode() -> u16 {
    binop_node_opcode(BinOpKind::Cat).expect("a join has a node")
}

/// A joined string is a new one. It is handed to the `String` variable being
/// assigned; anywhere else it, and whatever was made for its operands, has to
/// be kept in temporaries and released, which is not done here.
fn require_string_receiver(
    ctx: &LowerCtx,
    join: NodeId,
    operands: [NodeId; 2],
    expr_arena: &ExprArena,
) -> Result<(), LowerErrorKind> {
    let plain = |id: NodeId| {
        let id = unparenthesized(id, expr_arena);
        ctx.module.types.get(&id.0) == Some(&VbaType::String)
            && (matches!(expr_arena.get(id), ExprNode::Literal { .. })
                || ctx.is_variable_name(expr_arena, id)
                || ctx.is_constant_node(id))
    };
    if ctx.string_receiver.get() == Some(join) && operands.into_iter().all(plain) {
        Ok(())
    } else {
        Err(LowerErrorKind::UnsupportedNode)
    }
}

pub(super) fn lower_binop(
    ctx: &LowerCtx,
    op: BinOpKind,
    lhs_id: NodeId,
    rhs_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    if op == BinOpKind::Is {
        return super::objects::lower_is(ctx, lhs_id, rhs_id, expr_arena, arena);
    }
    // Each operand is converted to the type the operator takes it in.
    let lhs_ty = ctx.module.types.get(&lhs_id.0).ok_or(LowerErrorKind::Unresolved)?;
    let rhs_ty = ctx.module.types.get(&rhs_id.0).ok_or(LowerErrorKind::Unresolved)?;
    let types = operator_types(op, lhs_ty, rhs_ty).ok_or(LowerErrorKind::UnsupportedType)?;
    // A `Variant` result is made in a temporary of its own.
    if types.result == VbaType::Variant {
        return Err(LowerErrorKind::UnsupportedNode);
    }

    // A comparison of `Single` or `Double` values is made at the precision of
    // the first operand's type.
    let precision = (is_comparison_op(op) && !types.swapped)
        .then(|| conversion_tag(&types.left))
        .flatten()
        .filter(|&tag| coerce::has_precision(tag));
    let operand = |id: NodeId, to: &VbaType, arena: &mut NodeArena| -> Result<NodeRef, LowerErrorKind> {
        let tag = conversion_tag(to).ok_or(LowerErrorKind::UnsupportedType)?;
        let root = lower_expr_coerced(ctx, id, expr_arena, arena, Some(tag))?;
        let source = ctx.module.types.get(&id.0).and_then(conversion_tag);
        match (precision, source) {
            (Some(class), Some(source)) if coerce::is_floating(source) => {
                coerce::compared_float(ctx, id, root, source, class, expr_arena, arena)
            }
            _ => coerce_assign_value(ctx, id, root, tag, arena),
        }
    };
    let strings = is_comparison_op(op) && *lhs_ty == VbaType::String && *rhs_ty == VbaType::String;
    let made = match strings {
        true => super::condition::kept_string_operands(ctx, [lhs_id, rhs_id], expr_arena, arena)?,
        false => None,
    };
    let [mut lhs_ref, mut rhs_ref] = match made {
        Some(operands) => operands,
        None => [operand(lhs_id, &types.left, arena)?, operand(rhs_id, &types.right, arena)?],
    };
    // A number compared with a `Date` is converted even if it is a `Double`.
    if precision.is_some()
        && types.right == VbaType::Date
        && lhs_ty == &VbaType::Double
        && arena.get(lhs_ref).opcode() != 0x78
    {
        let double = conversion_tag(&VbaType::Double).ok_or(LowerErrorKind::UnsupportedType)?;
        lhs_ref = coerce::conversion(double, lhs_ref, double, arena);
    }
    let mut op = if types.concatenates { BinOpKind::Cat } else { op };
    if types.swapped {
        std::mem::swap(&mut lhs_ref, &mut rhs_ref);
        op = match op {
            BinOpKind::Le => BinOpKind::Ge,
            BinOpKind::Ge => BinOpKind::Le,
            BinOpKind::Lt => BinOpKind::Gt,
            BinOpKind::Gt => BinOpKind::Lt,
            other => other,
        };
    }

    let result_tag = vba_type_to_node_tag(&types.result).ok_or(LowerErrorKind::UnsupportedType)?;
    // The smallest `Long` `Mod` -1 has no value to compute and is not a
    // program the compiler gets through.
    if op == BinOpKind::Mod
        && whole_constant(arena, lhs_ref) == Some(i64::from(i32::MIN))
        && whole_constant(arena, rhs_ref) == Some(-1)
    {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    if let Some(folded) = fold_constants(op, lhs_ref, rhs_ref, Some(result_tag), arena) {
        return Ok(folded);
    }

    // Power (`^`) is its own bound-node opcode (0x1a).
    if op == BinOpKind::Pow {
        return Ok(arena.alloc(NodeArena::node(0x1a, result_tag, lhs_ref.0, rhs_ref.0, 0, 0)));
    }

    let opcode = binop_node_opcode(op).ok_or(LowerErrorKind::UnsupportedNode)?;

    if is_comparison_op(op) {
        return Ok(ctx.alloc_comparison(arena, opcode, 0, lhs_ref, rhs_ref));
    }
    if types.date_from_double {
        let double = conversion_tag(&VbaType::Double).ok_or(LowerErrorKind::UnsupportedType)?;
        let date = conversion_tag(&VbaType::Date).ok_or(LowerErrorKind::UnsupportedType)?;
        let node = arena.alloc(NodeArena::node(opcode, double, lhs_ref.0, rhs_ref.0, 0, 0));
        return convert(double, node, date, arena);
    }

    Ok(arena.alloc(NodeArena::node(opcode, result_tag, lhs_ref.0, rhs_ref.0, 0, 0)))
}

/// Widen a binary-operation operand to the operation type when its own type is
/// narrower. VB6 wraps such an operand in a coercion node whose emission is the
/// operand load followed by a single type-conversion opcode (e.g. Integer→Long
/// emits 0xe7, Long→Double emits 0xec). We model that with the synthetic
/// coercion node (opcode 0x78): target type tag in the node, operand as word[4].
///
/// Integer *literals* are already widened in place by `lower_lit_coerced`, so
/// they need no conversion node (VB6 folds the literal to the wider type).
pub(super) fn lower_unop(
    ctx: &LowerCtx,
    op: UnOpKind,
    operand_id: NodeId,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<NodeRef, LowerErrorKind> {
    let operand_ref = lower_expr(ctx, operand_id, expr_arena, arena)?;
    match op {
        // Unary plus is a no-op: the operand is emitted unchanged.
        UnOpKind::Pos => Ok(operand_ref),
        // Negate and Not are emitted through the generic operation emitter
        // (the single-operand arithmetic form: only `word[4]` is set, so no
        // right operand is emitted). The opcode byte is selected by that
        // emitter as RT_BINOP_BASE[op] + RT_TYPE_OFFSET[result type tag]:
        //   negate -> op 7 (base 0x00c6),  Not -> op 6 (base 0x00be).
        // Both use the arithmetic dispatch (RT_DISPATCH_FLAG & 0x10 == 0), so
        // the offset comes from the node's own (result) type tag.
        UnOpKind::Neg | UnOpKind::Not => {
            let operand_type = ctx.module.types.get(&operand_id.0).ok_or(LowerErrorKind::Unresolved)?;
            // A `Variant` result needs a temporary, and an object its default
            // member.
            if matches!(operand_type, VbaType::Variant | VbaType::Object) {
                return Err(LowerErrorKind::UnsupportedType);
            }
            let result_type = unary_type(op, operand_type);
            let source = conversion_tag(operand_type).ok_or(LowerErrorKind::UnsupportedType)?;
            let target = conversion_tag(&result_type).ok_or(LowerErrorKind::UnsupportedType)?;
            let value = convert(source, operand_ref, target, arena)?;
            let type_tag = vba_type_to_node_tag(&result_type).ok_or(LowerErrorKind::UnsupportedType)?;
            if let Some(folded) = fold_unary(op, value, type_tag, arena) {
                return Ok(folded);
            }
            let opcode = unary_node_opcode(op).ok_or(LowerErrorKind::UnsupportedNode)?;
            Ok(arena.alloc(NodeArena::node(opcode, type_tag, value.0, 0, 0, 0)))
        }
    }
}
