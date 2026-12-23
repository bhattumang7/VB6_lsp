//! The arguments of a call of a standard module's procedure.
//!
//! A variable is passed as it is. Anything else is a value: a `ByVal`
//! parameter takes it on the stack, a `ByRef` parameter takes the address of a
//! temporary holding it. A string made for the call is kept in a temporary that
//! is released by the statement.

use super::*;
use super::condition::{release, release_all, variant_variable_string};
use super::assign::{variable_slot, Slot};
use super::project::{named_type, NamedType};
use super::decl::*;
use super::expr::*;
use super::file_io::fixed_length;
use super::intrinsics::emit_coerced_expr_bytes;
use super::variant_operators::{
    converted_number, cvar_operand, emit_computed_string, is_computed_string, is_computed_variant,
    is_constant_name, is_variable, lower_variant_element_value, start_computed_variant_address,
    start_number_from_variant, start_string_from_computed, start_string_from_variant,
    start_variant_argument, string_bytes, variant_argument, variant_field,
    variant_reference_argument, Releases,
};
use super::element::{is_array_element, lower_element_reference};
use super::set::object_variable;
use super::assign::{class_string_read, emit_class_string_read, join_parts};
use super::stmt::{lower_converted, lower_expr_to_bytes};

/// The instruction storing an address in a temporary and pushing the
/// temporary's address.
const STORE_ADDRESS_TEMP: usize = 0x2c4;
/// The frame type context of a temporary holding an object reference.
const OBJECT_TEMP: usize = 0;
/// The instruction taking the address of a `Static` local.
const STATIC_ADDRESS: usize = 0x27c;
/// The instruction passing the value of a `Static` `Variant` local.
const STATIC_ARGUMENT_VARIANT: usize = 0x27d;

/// What is still to be done for an argument once the values of all the
/// arguments of the call are made. The temporaries holding what an argument is
/// passed in are placed, and listed for release, by this step, after those the
/// values of every argument needed.
pub(super) type Conversion<'a> = Box<dyn FnOnce() -> Result<Code, LowerErrorKind> + 'a>;

/// Nothing is left to do: `code` is what pushes the argument.
pub(super) fn converted<'a>(code: Code) -> Conversion<'a> {
    Box::new(move || Ok(code))
}

/// An argument whose value is made.
pub(super) struct StartedArgument<'a> {
    pub(super) finish: Conversion<'a>,
    /// The number of argument bytes it contributes.
    pub(super) size: u16,
    /// Set where making the value and converting it are not told apart, so
    /// that where the temporaries of the two go among those of other arguments
    /// is not implemented.
    pub(super) unsplit: bool,
}

/// The push bytes of argument `i`, and the number of argument bytes it
/// contributes (a `ByRef` argument pushes a 4-byte address). See
/// [`start_call_arg`].
pub(super) fn build_call_arg(
    ctx: &LowerCtx,
    proc: &BoundProc,
    i: usize,
    arg: NodeId,
    force_value: bool,
    expr_arena: &ExprArena,
) -> Result<(Code, u16), LowerErrorKind> {
    let started = start_call_arg(ctx, proc, i, arg, force_value, expr_arena)?;
    Ok(((started.finish)()?, started.size))
}

/// Make the value of argument `i`. `force_value` says the argument was
/// bracketed by the statement itself (`Foo(x)`), which passes a copy. `ByVal`
/// written at the argument makes a `Declare`'s `ByRef` parameter take the
/// value; an `As Any` parameter takes the argument in its own type.
pub(super) fn start_call_arg<'a>(
    ctx: &'a LowerCtx<'_>,
    proc: &'a BoundProc,
    i: usize,
    arg: NodeId,
    force_value: bool,
    expr_arena: &'a ExprArena,
) -> Result<StartedArgument<'a>, LowerErrorKind> {
    let param = proc.params.get(i).ok_or(LowerErrorKind::UnsupportedNode)?;
    let unwrapped = unparenthesized(arg, expr_arena);
    let bracketed = force_value || unwrapped != arg;
    let inner = named_by(ctx, unwrapped, expr_arena);
    let ty: &'a VbaType = match &param.vba_type {
        VbaType::Any => any_argument_type(ctx, inner)?,
        declared => declared,
    };
    let marked = ctx.module.node_spans.is_by_val(arg);
    let by_val = param.flags.by_val || (marked && proc.import.is_some());
    // Anywhere else the word changes nothing, unless the parameter is `ByRef`,
    // which is left to be refused.
    if marked && by_val {
        ctx.accept_by_val(arg);
    }
    if *ty == VbaType::String {
        ctx.accept_null_string(inner);
    }
    if bracketed && is_object(ctx, inner) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let place = !bracketed
        && (is_variable(ctx, inner, expr_arena) || is_array_element(ctx, inner, expr_arena));
    let size = if by_val { call_arg_bytes(ty) } else { 4 };
    let split = |finish| Ok(StartedArgument { finish, size, unsplit: false });
    let unsplit = |code| Ok(StartedArgument { finish: converted(code), size, unsplit: true });
    // A value made of nothing that needs temporaries of its own is made
    // entirely when it is converted.
    let pure = makes_no_parts(ctx, inner, expr_arena);
    if by_val {
        if matches!(ty, VbaType::Object) {
            return split(Box::new(move || object_by_value(ctx, inner, expr_arena)));
        }
        if matches!(ty, VbaType::Variant) {
            // A `Variant` takes `CVar(x)` as it takes `x`.
            let inner = cvar_operand(ctx, inner, expr_arena).unwrap_or(inner);
            if is_computed_variant(ctx, inner, expr_arena) {
                let (code, root) = start_variant_argument(ctx, inner, expr_arena)?;
                return split(release_when_converted(ctx, code, root));
            }
            if makes_no_parts(ctx, inner, expr_arena) {
                return split(Box::new(move || {
                    variant_by_value(ctx, inner, bracketed, expr_arena)
                }));
            }
            return unsplit(variant_by_value(ctx, inner, bracketed, expr_arena)?);
        }
        // A record and an array are not a plain value load.
        if matches!(ty, VbaType::UserDefined(_) | VbaType::Array(_)) {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        return split(start_byval_arg(ctx, inner, ty, place, bracketed, expr_arena)?);
    }
    // The result of an own `Function` passed `ByRef` is not implemented.
    if super::class::is_own_value_call(ctx, inner, expr_arena) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    if let VbaType::UserDefined(sym) = *ty {
        // A record is passed by the address of the variable holding it.
        if !bracketed && !ctx.module.class_field_info.contains_key(&sym) {
            return split(converted(record_argument(ctx, proc, sym, inner)?));
        }
    }
    if !bracketed && is_place(ctx, inner, expr_arena) {
        if pure {
            return split(Box::new(move || byref_place(ctx, inner, ty, expr_arena)));
        }
        // An array locked for the call takes its temporary when the argument is
        // converted; the rest of an address is part of the value.
        let locks = ctx.listed_locks();
        let code = byref_place(ctx, inner, ty, expr_arena)?;
        if ctx.listed_locks() == locks {
            return split(converted(code));
        }
        return unsplit(code);
    }
    if !bracketed && !is_value_expression(ctx, inner, expr_arena) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    match ty {
        VbaType::String => split(string_by_ref(ctx, inner, expr_arena)?),
        VbaType::Variant if is_computed_variant(ctx, inner, expr_arena) => {
            let (code, root) = start_computed_variant_address(ctx, inner, expr_arena)?;
            split(release_when_converted(ctx, code, root))
        }
        VbaType::Variant if pure => split(Box::new(move || {
            variant_reference_argument(ctx, inner, expr_arena)
        })),
        VbaType::Variant => unsplit(variant_reference_argument(ctx, inner, expr_arena)?),
        _ => split(number_by_ref(ctx, inner, ty, expr_arena)?),
    }
}

/// `code`, which leaves a computed `Variant`: what holds it is listed for
/// release when the argument takes it.
fn release_when_converted<'a>(ctx: &'a LowerCtx<'_>, code: Code, root: Releases) -> Conversion<'a> {
    Box::new(move || {
        release_all(ctx, root);
        Ok(code)
    })
}

/// Whether making the value of `id` needs no temporary for any part of it: a
/// constant or a variable, an array element whose indices are such, or numbers
/// operated on, or two strings joined, that are all such.
pub(super) fn makes_no_parts(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let id = unparenthesized(id, expr_arena);
    let ty = ctx.module.types.get(&id.0);
    let number = |id: NodeId| {
        !matches!(ctx.module.types.get(&id.0), Some(VbaType::String | VbaType::Variant))
            && makes_no_parts(ctx, id, expr_arena)
    };
    // A join makes its result in a temporary, so is no part of anything here.
    let part = |id: NodeId| {
        ctx.module.types.get(&id.0) == Some(&VbaType::String)
            && join_parts(ctx, id, expr_arena).is_none()
            && fixed_length(ctx, id).is_none()
            && makes_no_parts(ctx, id, expr_arena)
    };
    if let Some((lhs, rhs)) = join_parts(ctx, id, expr_arena) {
        return ty == Some(&VbaType::String) && part(lhs) && part(rhs);
    }
    match expr_arena.get(id) {
        ExprNode::Literal { .. } => true,
        ExprNode::BinOp { lhs, rhs, .. } => {
            ty != Some(&VbaType::Variant) && number(*lhs) && number(*rhs)
        }
        ExprNode::UnOp { operand, .. } => ty != Some(&VbaType::Variant) && number(*operand),
        ExprNode::Call { args, .. } => {
            let ExprNode::ArgList { args } = expr_arena.get(*args) else {
                return false;
            };
            if is_array_element(ctx, id, expr_arena) {
                return args.iter().all(|&index| number(index));
            }
            // A conversion or `Len` with a number for its result works on the
            // value where it is.
            matches!(
                ctx.module.builtins.get(&id.0),
                Some(BuiltinCall::Convert(_) | BuiltinCall::Unary(_))
            ) && !matches!(ty, Some(VbaType::String | VbaType::Variant | VbaType::Object) | None)
                && args.iter().all(|&arg| part(arg) || number(arg))
        }
        // A record's field is where its record is.
        ExprNode::MemberAccess { base, .. } if !is_variable(ctx, id, expr_arena) => {
            is_constant_name(ctx, id)
                || (class_string_read(ctx, id, expr_arena).is_none()
                    && is_place(ctx, id, expr_arena)
                    && makes_no_parts(ctx, *base, expr_arena))
        }
        _ => {
            is_constant_name(ctx, id)
                || (!names_procedure_call(ctx, id, expr_arena)
                    && class_string_read(ctx, id, expr_arena).is_none()
                    && is_variable(ctx, id, expr_arena))
        }
    }
}

/// Whether argument `arg` of parameter `i` of a `Declare`d procedure passes a
/// `String` to the DLL: the parameter is a `String`, or is `As Any` and is given
/// a `String` with `ByVal` written.
pub(super) fn is_declared_string(
    ctx: &LowerCtx,
    proc: &BoundProc,
    i: usize,
    arg: NodeId,
    expr_arena: &ExprArena,
) -> bool {
    match proc.params.get(i).map(|p| &p.vba_type) {
        Some(VbaType::String) => true,
        Some(VbaType::Any) if ctx.module.node_spans.is_by_val(arg) => {
            let inner = named_by(ctx, unparenthesized(arg, expr_arena), expr_arena);
            ctx.module.types.get(&inner.0) == Some(&VbaType::String)
        }
        _ => false,
    }
}

/// A `String` argument of a `Declare`d procedure: what pushes it, and what puts
/// the characters the DLL left back where the argument came from.
pub(super) struct DeclaredString {
    pub(super) push: Code,
    pub(super) copy_back: Option<Code>,
}

/// What makes a [`DeclaredString`] once the values of all the arguments are
/// made.
pub(super) type DeclaredConversion<'a> =
    Box<dyn FnOnce() -> Result<DeclaredString, LowerErrorKind> + 'a>;

/// The DLL is given an ANSI copy of the string, kept in a temporary which the
/// statement releases: the copy itself with `ByVal`, else the temporary's
/// address. A `String` variable or record field gets the characters back after
/// the call.
pub(super) fn start_declared_string<'a>(
    ctx: &'a LowerCtx<'_>,
    proc: &'a BoundProc,
    i: usize,
    arg: NodeId,
    force_value: bool,
    expr_arena: &'a ExprArena,
) -> Result<DeclaredConversion<'a>, LowerErrorKind> {
    const TO_ANSI: u8 = 0x34;
    const TO_UNICODE: [u8; 2] = [0xfc, 0x58];
    const LOAD: u8 = 0x6c;
    const ADDRESS: u8 = 0x04;
    let param = proc.params.get(i).ok_or(LowerErrorKind::UnsupportedNode)?;
    let unwrapped = unparenthesized(arg, expr_arena);
    let bracketed = force_value || unwrapped != arg;
    let inner = named_by(ctx, unwrapped, expr_arena);
    let marked = ctx.module.node_spans.is_by_val(arg);
    if marked {
        ctx.accept_by_val(arg);
    }
    let by_val = param.flags.by_val || marked;
    // TODO(not implemented): fixed-length strings.
    if fixed_length(ctx, inner).is_some() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    // No string at all is passed as it is: there are no characters to copy.
    if by_val && ctx.is_null_string(inner) {
        ctx.accept_null_string(inner);
        let source =
            start_byval_arg(ctx, inner, &VbaType::String, false, bracketed, expr_arena)?;
        return Ok(Box::new(move || Ok(DeclaredString { push: source()?, copy_back: None })));
    }
    let element = is_array_element(ctx, inner, expr_arena);
    let copied_back = !bracketed
        && ctx.module.types.get(&inner.0) == Some(&VbaType::String)
        && is_place(ctx, inner, expr_arena)
        && class_string_read(ctx, inner, expr_arena).is_none();
    // TODO(not implemented): copying back to an array element, and `ByRef`
    // arguments that nothing is copied back to.
    if (copied_back && element) || (!by_val && !copied_back) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let place = !bracketed && (element || is_variable(ctx, inner, expr_arena));
    let source =
        start_byval_arg(ctx, inner, &VbaType::String, place, bracketed, expr_arena)?;
    Ok(Box::new(move || {
        let mut push = source()?;
        let mut temp = 0;
        keep(
            ctx,
            |out| {
                temp = ctx.take_temp(5, true);
                out.push(ADDRESS);
                out.extend_from_slice(&temp.to_le_bytes());
                out.push(TO_ANSI);
                temp
            },
            &mut push,
        )?;
        push.push(if by_val { LOAD } else { ADDRESS });
        push.extend_from_slice(&temp.to_le_bytes());
        let copy_back = copied_back
            .then(|| {
                let mut code = Code::new();
                code.push(LOAD);
                code.extend_from_slice(&temp.to_le_bytes());
                code.append(&byref_place(ctx, inner, &VbaType::String, expr_arena)?);
                code.extend_from_slice(&TO_UNICODE);
                Ok::<_, LowerErrorKind>(code)
            })
            .transpose()?;
        Ok(DeclaredString { push, copy_back })
    }))
}

/// The type an argument of an `As Any` parameter is passed as.
fn any_argument_type<'m>(ctx: &LowerCtx<'m>, id: NodeId) -> Result<&'m VbaType, LowerErrorKind> {
    match ctx.module.types.get(&id.0) {
        Some(
            ty @ (VbaType::Byte
            | VbaType::Boolean
            | VbaType::Integer
            | VbaType::Long
            | VbaType::Single
            | VbaType::Double
            | VbaType::Date
            | VbaType::Currency),
        ) => Ok(ty),
        // A `String` given to `As Any` is passed this way only with `ByVal`,
        // which `declared_string_argument` takes.
        // TODO(not implemented): the other argument types.
        _ => Err(LowerErrorKind::UnsupportedType),
    }
}

/// The argument of a `ByVal Object` parameter: the reference an object variable
/// holds, kept in a temporary of its own, which the statement releases. Any
/// other source is not implemented.
fn object_by_value(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let variable = object_variable(ctx, id, expr_arena)?.ok_or(LowerErrorKind::UnsupportedNode)?;
    let mut statement = ctx.statement_releases.borrow_mut();
    let releases = statement.as_mut().ok_or(LowerErrorKind::UnsupportedNode)?;
    let temp = ctx.take_temp(OBJECT_TEMP, true);
    let mut code = Code::new();
    variable.emit_load(ctx, &mut code)?;
    emit_object_temp_store(temp, &mut code);
    releases.objects.push(temp);
    Ok(code)
}

/// Store the reference on the stack in a temporary, which takes a reference of
/// its own; the value stays on the stack.
pub(super) fn emit_object_temp_store(temp: i16, out: &mut Code) {
    out.extend_from_slice(&[0xfd, 0x9c]);
    out.extend_from_slice(&temp.to_le_bytes());
}

/// Whether `id` is an object. In brackets it stands for the value of its
/// default member, which is not implemented.
pub(super) fn is_object(ctx: &LowerCtx, id: NodeId) -> bool {
    // Records are included: none is passed in brackets either.
    matches!(ctx.module.types.get(&id.0), Some(VbaType::Object | VbaType::UserDefined(_)))
}

/// The argument `id` with the empty brackets of `a()` taken away: after the name
/// of an array variable they change nothing.
pub(super) fn named_by(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> NodeId {
    let ExprNode::Call { func, args } = *expr_arena.get(id) else {
        return id;
    };
    let empty = matches!(expr_arena.get(args), ExprNode::ArgList { args } if args.is_empty());
    let array = matches!(ctx.module.types.get(&func.0), Some(VbaType::Array(_)));
    if empty && array && is_variable(ctx, func, expr_arena) {
        func
    } else {
        id
    }
}

/// Push the address of the record variable `id`, passed to a parameter of
/// `proc` declared as the record `sym` names in its module.
fn record_argument(
    ctx: &LowerCtx,
    proc: &BoundProc,
    sym: u32,
    id: NodeId,
) -> Result<Code, LowerErrorKind> {
    let resolution = ctx.module.resolutions.get(&id.0).ok_or(LowerErrorKind::UnsupportedNode)?;
    let (slot, ty) = variable_slot(ctx, resolution)?;
    let VbaType::UserDefined(source) = *ty else {
        return Err(LowerErrorKind::UnsupportedType);
    };
    // Each module has its own names for types: the declarations are compared.
    // The variable's type is named as the module declaring it names it.
    let holder = match slot {
        Slot::Imported { module, .. } => {
            ctx.project.get(module).copied().flatten().ok_or(LowerErrorKind::Unresolved)?
        }
        _ => ctx.module,
    };
    let declaring = std::iter::once(ctx.module)
        .chain(ctx.project.iter().flatten().copied())
        .find(|module| module.procs.iter().any(|p| std::ptr::eq(p, proc)))
        .ok_or(LowerErrorKind::Unresolved)?;
    let (NamedType::Record { decl: held, .. }, NamedType::Record { decl: taken, .. }) = (
        named_type(holder, ctx.project, source)?,
        named_type(declaring, ctx.project, sym)?,
    ) else {
        return Err(LowerErrorKind::UnsupportedType);
    };
    if !std::ptr::eq(held, taken) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let mut code = Code::new();
    slot.emit_address(ctx, &mut code);
    Ok(code)
}

/// The argument of a `ByVal Variant` parameter.
fn variant_by_value(
    ctx: &LowerCtx,
    id: NodeId,
    bracketed: bool,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let is_variant = ctx.module.types.get(&id.0) == Some(&VbaType::Variant);
    let variable = is_variable(ctx, id, expr_arena);
    let element = is_array_element(ctx, id, expr_arena);
    let field = variant_field(ctx, id, expr_arena);
    if is_variant && (variable || element || field.is_some()) {
        // A bracketed `Variant` variable is not implemented.
        if bracketed {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        if element {
            return variant_element_argument(ctx, id, expr_arena);
        }
        if let Some(slot) = field {
            let mut code = Code::new();
            slot.emit_variant_argument(ctx, &mut code);
            return Ok(code);
        }
        let resolution = ctx.module.resolutions.get(&id.0).ok_or(LowerErrorKind::Unresolved)?;
        let mut code = Code::new();
        if let NameResolution::Local { local_idx, .. } = resolution {
            if ctx.proc.locals[*local_idx].is_static {
                let arena = NodeArena::new();
                let mut emitter = Emitter::new(&arena);
                emitter.emit_opcode(STATIC_ARGUMENT_VARIANT);
                let opcode = emitter.into_code();
                let offset = ctx.static_offsets[*local_idx];
                emit_static_access(ctx, &mut code, &opcode[0..opcode.len()], offset);
                return Ok(code);
            }
        }
        let (slot, _) = variable_slot(ctx, resolution)?;
        slot.emit_variant_argument(ctx, &mut code);
        return Ok(code);
    }
    variant_argument(ctx, id, expr_arena)
}

/// The element of a `Variant` array, pushed for a `ByVal` parameter.
fn variant_element_argument(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let ExprNode::Call { func, args } = *expr_arena.get(id) else {
        return Err(LowerErrorKind::UnsupportedNode);
    };
    let mut arena = NodeArena::new();
    let element = lower_element_reference(ctx, func, args, expr_arena, &mut arena, false)?
        .ok_or(LowerErrorKind::UnsupportedNode)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(element, 3);
    Ok(emitter.into_code())
}

/// Whether `id` names storage a procedure can write to: a variable, an array
/// element or a record field. A bracketed expression is a value.
pub(super) fn is_place(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    if is_variable(ctx, id, expr_arena) || is_array_element(ctx, id, expr_arena) {
        return true;
    }
    let ExprNode::MemberAccess { base, member, bang: false, .. } = *expr_arena.get(id) else {
        return false;
    };
    resolve_udt_field(ctx, id, base, member).is_ok()
}

/// Push the address of the place `id`, passed to a `ByRef` parameter of type
/// `ty`.
pub(super) fn byref_place(
    ctx: &LowerCtx,
    id: NodeId,
    ty: &VbaType,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    // A variable of another type is passed through a converted copy or
    // wrapper, as is a fixed-length string: neither is implemented.
    if Some(ty) != ctx.module.types.get(&id.0) || fixed_length(ctx, id).is_some() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    place_address(ctx, id, ty, expr_arena)
}

/// Push the address of a variable, an array element or a record field of type
/// `ty`, which a `ByRef` parameter takes.
fn place_address(
    ctx: &LowerCtx,
    id: NodeId,
    ty: &VbaType,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let mut code = Code::new();
    if let ExprNode::Call { func, args } = *expr_arena.get(id) {
        let mut arena = NodeArena::new();
        let element = lower_element_reference(ctx, func, args, expr_arena, &mut arena, true)?
            .ok_or(LowerErrorKind::UnsupportedNode)?;
        let tag = (arena.get(element).w[0] >> 16) as u16;
        let address = arena.alloc(NodeArena::node(0x11, tag, element.0, 0, 0, 0));
        let mut emitter = Emitter::new(&arena);
        emitter.emit_expr(address, 2);
        return Ok(emitter.into_code());
    }
    if let ExprNode::MemberAccess { base, member, bang: false, .. } = *expr_arena.get(id) {
        if !is_variable(ctx, id, expr_arena) {
            let field = resolve_udt_field(ctx, id, base, member)?;
            field.slot.emit_address(ctx, &mut code);
            return Ok(code);
        }
    }
    let resolution = ctx.module.resolutions.get(&id.0).ok_or(LowerErrorKind::Unresolved)?;
    let local = match resolution {
        NameResolution::Local { local_idx, .. } => Some(*local_idx),
        _ => None,
    };
    if let VbaType::Array(element) = ty {
        return whole_array(ctx, resolution, element);
    }
    if let Some(local_idx) = local.filter(|&idx| ctx.proc.locals[idx].is_static) {
        let arena = NodeArena::new();
        let mut emitter = Emitter::new(&arena);
        emitter.emit_opcode(STATIC_ADDRESS);
        let opcode = emitter.into_code();
        emit_static_access(ctx, &mut code, &opcode[0..opcode.len()], ctx.static_offsets[local_idx]);
        return Ok(code);
    }
    // An object is passed from the procedure's own variables only.
    let supported = match ty {
        VbaType::Object => local.is_some(),
        VbaType::UserDefined(_) => false,
        _ => true,
    };
    if !supported {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let (slot, _) = variable_slot(ctx, resolution)?;
    slot.emit_address(ctx, &mut code);
    Ok(code)
}

/// Push what an array parameter takes for the whole array `resolution` names:
/// the address of the variable holding it. A fixed array is held in place, so
/// its address goes into a temporary and the temporary's address is passed.
fn whole_array(
    ctx: &LowerCtx,
    resolution: &NameResolution,
    element: &VbaType,
) -> Result<Code, LowerErrorKind> {
    // A record or class is named per module, so elements of one are not
    // compared here.
    if matches!(element, VbaType::UserDefined(_)) {
        return Err(LowerErrorKind::UnsupportedType);
    }
    let fixed = match resolution {
        NameResolution::Local { local_idx, .. } => {
            let local = &ctx.proc.locals[*local_idx];
            // A `Static` array is passed through a different temporary.
            if local.is_static {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            local.array_dims.is_some()
        }
        NameResolution::Param { param_idx, .. } => {
            // A `ParamArray` may not be handed on.
            if ctx.proc.params[*param_idx].flags.param_array {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            false
        }
        other => ctx
            .module_variable(other)
            .ok_or(LowerErrorKind::UnsupportedNode)?
            .0
            .array_dims
            .is_some(),
    };
    let (slot, _) = variable_slot(ctx, resolution)?;
    let mut code = Code::new();
    slot.emit_address(ctx, &mut code);
    if fixed {
        let temp = ctx.take_temp(2, false);
        let arena = NodeArena::new();
        let mut emitter = Emitter::new(&arena);
        emitter.emit_opcode_with_operand(STORE_ADDRESS_TEMP, temp as u16);
        code.append(&emitter.into_code());
    }
    Ok(code)
}

/// Whether `id` names a dynamic array the procedure declares itself and keeps
/// in its frame.
pub(super) fn is_own_dynamic_array(ctx: &LowerCtx, id: NodeId) -> bool {
    matches!(
        ctx.module.resolutions.get(&id.0),
        Some(NameResolution::Local { local_idx, .. })
            if !ctx.proc.locals[*local_idx].is_static
                && ctx.proc.locals[*local_idx].array_dims.is_none()
    )
}

/// An expression that is not a place a procedure could write to.
fn is_value_expression(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    match expr_arena.get(id) {
        ExprNode::Literal { .. } | ExprNode::BinOp { .. } | ExprNode::UnOp { .. } => true,
        _ => {
            is_constant_name(ctx, id)
                || ctx.module.builtins.contains_key(&id.0)
                || is_computed_string(ctx, id, expr_arena)
                || names_procedure_call(ctx, id, expr_arena)
                || is_bound_call(ctx, id, expr_arena)
        }
    }
}

fn is_bound_call(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    matches!(expr_arena.get(id), ExprNode::Call { func, .. }
        if super::bounds::bound_function(ctx, *func, expr_arena).is_some())
}

fn names_procedure_call(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let name = match expr_arena.get(id) {
        ExprNode::Call { func, .. } => *func,
        _ => id,
    };
    names_procedure(ctx.module.resolutions.get(&name.0))
}

/// A `ByVal` argument. A variable of the parameter's type is pushed by its size;
/// anything else is converted like an assigned value.
pub(super) fn start_byval_arg<'a>(
    ctx: &'a LowerCtx<'_>,
    id: NodeId,
    ty: &'a VbaType,
    place: bool,
    bracketed: bool,
    expr_arena: &'a ExprArena,
) -> Result<Conversion<'a>, LowerErrorKind> {
    let source = ctx.module.types.get(&id.0);
    if matches!(ty, VbaType::String) {
        if let Some(conversion) = start_string_from_variant(ctx, id, expr_arena)? {
            return Ok(conversion);
        }
        // A field or element read where it is.
        let read_in_place = !bracketed
            && source == Some(ty)
            && !is_value_expression(ctx, id, expr_arena)
            && class_string_read(ctx, id, expr_arena).is_none();
        if !(place && source == Some(ty) || read_in_place) {
            let value = string_value(ctx, id, expr_arena)?;
            return Ok(Box::new(move || {
                release_all(ctx, value.listed);
                let mut code = value.code;
                if value.made {
                    keep(ctx, |out| alloc_concat_temp(ctx, out), &mut code)?;
                }
                Ok(code)
            }));
        }
    }
    if fixed_length(ctx, id).is_some() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    if let (true, Some(off)) = (place && source == Some(ty), arg_var_offset(ctx, id)) {
        let mut code = Code::new();
        emit_sized_value_load(static_var_size(ty), off, &mut code);
        return Ok(converted(code));
    }
    let tag = conversion_tag(ty);
    if is_made_elsewhere(ctx, id, expr_arena) {
        let number = start_number_from_made(ctx, id, ty, expr_arena)?;
        return Ok(Box::new(move || {
            let (arena, root) = number()?;
            let mut emitter = Emitter::new(&arena);
            let on_stack = emitter.emit_expr(root, 2) & 1 == 0;
            let mut code = emitter.into_code();
            if !on_stack {
                match ty {
                    VbaType::Single => code.push(0x37),
                    VbaType::Double | VbaType::Date => code.push(0x39),
                    _ => {}
                }
            }
            Ok(code)
        }));
    }
    Ok(converted(emit_coerced_expr_bytes(ctx, id, tag, Some(ty), expr_arena)?))
}

/// Whether `id` is made in a temporary before a number can be had from it.
fn is_made_elsewhere(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    is_computed_string(ctx, id, expr_arena)
        || is_computed_variant(ctx, id, expr_arena)
        || class_string_read(ctx, id, expr_arena).is_some()
}

/// What converts a value to a number once the values of all the arguments are
/// made.
type NumberConversion<'a> =
    Box<dyn FnOnce() -> Result<(NodeArena, NodeRef), LowerErrorKind> + 'a>;

/// The number of type `ty` had from such a value.
fn start_number_from_made<'a>(
    ctx: &'a LowerCtx<'_>,
    id: NodeId,
    ty: &'a VbaType,
    expr_arena: &'a ExprArena,
) -> Result<NumberConversion<'a>, LowerErrorKind> {
    if is_computed_variant(ctx, id, expr_arena) {
        let tag = conversion_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?;
        let (arena, node, root) = start_number_from_variant(ctx, id, expr_arena, tag)?;
        Ok(Box::new(move || {
            release_all(ctx, root);
            Ok((arena, node))
        }))
    } else {
        start_number_from_string(ctx, id, ty, expr_arena)
    }
}

/// Run `make` to keep the string on the stack in a temporary, which the
/// statement releases. A statement that releases nothing is refused.
fn keep(
    ctx: &LowerCtx,
    make: impl FnOnce(&mut Code) -> i16,
    code: &mut Code,
) -> Result<(), LowerErrorKind> {
    if ctx.statement_releases.borrow().is_none() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let temp = make(code);
    release(ctx, vec![temp]);
    Ok(())
}

/// The `String` a value argument is, pushed.
struct StringValue {
    code: Code,
    /// Whether it was made here, so that no variable or constant holds it.
    made: bool,
    /// What is listed for release when the string is taken.
    listed: Releases,
}

/// Push the `String` a value argument is.
fn string_value(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<StringValue, LowerErrorKind> {
    let mut code = Code::new();
    let value = |code, made| StringValue { code, made, listed: Releases::default() };
    if is_computed_string(ctx, id, expr_arena) {
        if ctx.statement_releases.borrow().is_none() {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        release(ctx, emit_computed_string(ctx, id, expr_arena, &mut code)?);
        return Ok(value(code, true));
    }
    if let Some(read) = class_string_read(ctx, id, expr_arena) {
        // The temporary the field is read into is what gets released.
        if ctx.statement_releases.borrow().is_none() {
            return Err(LowerErrorKind::UnsupportedNode);
        }
        let temp = emit_class_string_read(ctx, read, &mut code)?;
        let listed = Releases { strings: vec![temp], ..Releases::default() };
        return Ok(StringValue { code, made: false, listed });
    }
    // The string made of a `Variant` variable or field is a new one.
    let inner = unparenthesized(id, expr_arena);
    if ctx.module.types.get(&inner.0) == Some(&VbaType::Variant)
        && (is_variable(ctx, inner, expr_arena) || variant_field(ctx, inner, expr_arena).is_some())
    {
        return Ok(value(variant_variable_string(ctx, inner, expr_arena)?, true));
    }
    if is_computed_variant(ctx, id, expr_arena) {
        let (code, listed) = start_string_from_computed(ctx, id, expr_arena)?;
        return Ok(StringValue { code, made: true, listed });
    }
    if ctx.module.types.get(&inner.0) == Some(&VbaType::Variant)
        && is_array_element(ctx, inner, expr_arena)
    {
        return Ok(value(variant_element_string(ctx, inner, expr_arena)?, true));
    }
    if converted_number(ctx, id, expr_arena) {
        let (code, _) = lower_converted(ctx, id, expr_arena, conversion_tag(&VbaType::String), 2)?;
        return Ok(value(code, true));
    }
    if !is_held_string(ctx, id, expr_arena) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    Ok(value(lower_expr_to_bytes(ctx, id, expr_arena)?, false))
}

/// The `String` made of the `Variant` array element `id`, pushed.
fn variant_element_string(
    ctx: &LowerCtx,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<Code, LowerErrorKind> {
    let target = conversion_tag(&VbaType::String).ok_or(LowerErrorKind::UnsupportedType)?;
    let source = conversion_tag(&VbaType::Variant).ok_or(LowerErrorKind::UnsupportedType)?;
    let mut arena = NodeArena::new();
    let element = lower_variant_element_value(ctx, id, expr_arena, &mut arena)?;
    let mut emitter = Emitter::new(&arena);
    emitter.emit_expr(element, 2);
    emitter.emit_conversion(i32::from(target), i32::from(source));
    Ok(emitter.into_code())
}

/// Whether `id` is a `String` that a constant or a variable holds.
pub(super) fn is_held_string(ctx: &LowerCtx, id: NodeId, expr_arena: &ExprArena) -> bool {
    let held = matches!(expr_arena.get(id), ExprNode::Literal { .. })
        || is_constant_name(ctx, id)
        || is_variable(ctx, id, expr_arena)
        || is_array_element(ctx, id, expr_arena);
    held && ctx.module.types.get(&id.0) == Some(&VbaType::String)
        && fixed_length(ctx, id).is_none()
}

/// A string value passed `ByRef`: a made string is moved into the temporary, one
/// held elsewhere is copied into it, and the temporary's address is pushed.
fn string_by_ref<'a>(
    ctx: &'a LowerCtx<'_>,
    id: NodeId,
    expr_arena: &ExprArena,
) -> Result<Conversion<'a>, LowerErrorKind> {
    // A class's string is already in a temporary of its own.
    if class_string_read(ctx, id, expr_arena).is_some() {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let value = string_value(ctx, id, expr_arena)?;
    Ok(Box::new(move || {
        release_all(ctx, value.listed);
        hold_string(ctx, value.code, value.made)
    }))
}

/// The address of the temporary that keeps the `String` `code` leaves, which
/// was `made` for this use or is a copy of one held elsewhere.
pub(super) fn hold_string(ctx: &LowerCtx, mut code: Code, made: bool) -> Result<Code, LowerErrorKind> {
    keep(
        ctx,
        |out| {
            let temp = ctx.take_temp(5, true);
            if made {
                out.extend_from_slice(&[0xfd, 0xc7]);
            } else {
                out.push(0x43);
            }
            out.extend_from_slice(&temp.to_le_bytes());
            if !made {
                out.push(0x04);
                out.extend_from_slice(&temp.to_le_bytes());
            }
            temp
        },
        &mut code,
    )?;
    Ok(code)
}

/// The value of a computed string converted to a number of type `ty`. The
/// string is kept in a temporary while it is converted.
fn start_number_from_string<'a>(
    ctx: &'a LowerCtx<'_>,
    id: NodeId,
    ty: &'a VbaType,
    expr_arena: &'a ExprArena,
) -> Result<NumberConversion<'a>, LowerErrorKind> {
    let tag = conversion_tag(ty).ok_or(LowerErrorKind::UnsupportedType)?;
    let value = string_value(ctx, id, expr_arena)?;
    Ok(Box::new(move || {
        release_all(ctx, value.listed);
        let mut code = value.code;
        if value.made {
            keep(ctx, |out| alloc_concat_temp(ctx, out), &mut code)?;
        }
        let mut arena = NodeArena::new();
        let string = string_bytes(&code, &mut arena);
        let root = coerce_assign_value(ctx, id, string, tag, &mut arena)?;
        Ok((arena, root))
    }))
}

/// A number, date or `Boolean` passed `ByRef`: the value is stored in a
/// temporary of the parameter's type and the temporary's address is pushed.
fn number_by_ref<'a>(
    ctx: &'a LowerCtx<'_>,
    id: NodeId,
    ty: &'a VbaType,
    expr_arena: &'a ExprArena,
) -> Result<Conversion<'a>, LowerErrorKind> {
    // Refused before the value is looked at.
    number_store(ty)?;
    let made = is_made_elsewhere(ctx, id, expr_arena);
    if !made && ctx.module.types.get(&id.0) == Some(&VbaType::Object) {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    let number: NumberConversion<'a> = if made {
        start_number_from_made(ctx, id, ty, expr_arena)?
    } else {
        let mut arena = NodeArena::new();
        let mut root = lower_expr(ctx, id, expr_arena, &mut arena)?;
        if let Some(tag) = conversion_tag(ty) {
            root = coerce_assign_value(ctx, id, root, tag, &mut arena)?;
        }
        Box::new(move || Ok((arena, root)))
    };
    Ok(Box::new(move || {
        let (arena, root) = number()?;
        store_number_by_ref(ctx, ty, &arena, root)
    }))
}

/// The store instruction and the kind of temporary for a number of type `ty`.
fn number_store(ty: &VbaType) -> Result<(usize, usize), LowerErrorKind> {
    match ty {
        VbaType::Byte => Ok((0x2c2, 1)),
        VbaType::Boolean | VbaType::Integer => Ok((0x2c3, 1)),
        VbaType::Long | VbaType::Single => Ok((0x2c4, 2)),
        VbaType::Double | VbaType::Date | VbaType::Currency => Ok((0x2c5, 4)),
        _ => Err(LowerErrorKind::UnsupportedNode),
    }
}

/// The number `root` stored in a temporary of type `ty`, and the temporary's
/// address.
pub(super) fn store_number_by_ref(
    ctx: &LowerCtx,
    ty: &VbaType,
    arena: &NodeArena,
    root: NodeRef,
) -> Result<Code, LowerErrorKind> {
    let (store, kind) = number_store(ty)?;
    let temp = ctx.take_temp(kind, false);
    let mut emitter = Emitter::new(arena);
    let on_fpu = emitter.emit_expr(root, 2) & 1 != 0;
    // A floating value still on the FPU has a store of its own.
    let fpu = on_fpu && matches!(ty, VbaType::Single | VbaType::Double | VbaType::Date);
    emitter.emit_opcode_with_operand(store + if fpu { 4 } else { 0 }, temp as u16);
    Ok(emitter.into_code())
}
