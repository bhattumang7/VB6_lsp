
use super::*;
use super::decl::*;
use super::expr::*;

/// Parts of argument coercion that have no implementation.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum MissingStep {
    OmittedDefault,
    ArrayArgument,
    ReferenceBinding,
}

impl MissingStep {
    pub(super) fn as_lower_error(self) -> LowerError {
        LowerError::UnsupportedNode
    }
}

/// How an argument expression is classified against its parameter.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[allow(dead_code)]
enum ArgumentClass {
    Simple = 4,
    TypeMismatch = 5,
    Common = 7,
    Array = 8,
    ObjectSlot9 = 9,
    ObjectSlotC = 0xc,
}

/// What the caller must emit for an argument.
#[derive(Debug)]
pub(super) enum ArgCoerceOutcome {
    /// Push this node as a value (ByVal).
    Value(NodeRef),
    /// Push the address of the variable at this frame offset (ByRef).
    AddressOfOriginal(i16),
}

/// Coerce one call argument to its parameter type and passing mode.
/// Handles plain variables of the classified types; everything else errors.
#[allow(dead_code, unused_variables)]
pub(super) fn coerce_argument(
    ctx: &LowerCtx,
    arg_id: NodeId,
    param_ty: &VbaType,
    by_val: bool,
    flags: u32,
    expr_arena: &ExprArena,
    arena: &mut NodeArena,
) -> Result<ArgCoerceOutcome, LowerError> {
    let _ = MissingStep::OmittedDefault;

    if matches!(param_ty, VbaType::Array(_)) {
        return Err(MissingStep::ArrayArgument.as_lower_error());
    }

    if matches!(param_ty, VbaType::Integer) && argument_class(param_ty, by_val) == Some(4)
    {
        return lower_expr_coerced(ctx, arg_id, expr_arena, arena, vba_type_to_node_tag(param_ty))
            .map(ArgCoerceOutcome::Value);
    }

    if argument_class(param_ty, by_val) == Some(9)
        && object_variable_needs_no_normalizing()
    {
        return lower_expr_coerced(ctx, arg_id, expr_arena, arena, vba_type_to_node_tag(param_ty))
            .map(ArgCoerceOutcome::Value);
    }

    if argument_class(param_ty, by_val) == Some(7) {
        let is_plain_same_type_var = matches!(expr_arena.get(arg_id), ExprNode::NameRef { .. })
            && matches!(
                ctx.module.resolutions.get(&arg_id.0),
                Some(NameResolution::Local { .. })
            )
            && ctx.module.types.get(&arg_id.0) == Some(param_ty);
        if is_plain_same_type_var {
            let off = arg_var_offset(ctx, arg_id).ok_or(LowerError::UnsupportedNode)?;
            return Ok(ArgCoerceOutcome::AddressOfOriginal(off));
        }
        return Err(MissingStep::ReferenceBinding.as_lower_error());
    }

    Err(MissingStep::ReferenceBinding.as_lower_error())
}

/// Argument class for the type and mode pairs that are handled.
pub(super) fn argument_class(param_ty: &VbaType, by_val: bool) -> Option<i32> {
    match (param_ty, by_val) {
        (VbaType::Integer, false) | (VbaType::String, false) | (VbaType::Variant, false) => {
            Some(7)
        }
        (VbaType::Integer, true) | (VbaType::Variant, true) => Some(4),
        (VbaType::Object, true) => Some(9),
        _ => None,
    }
}

/// (access mode, flags) for a property-style argument: Object is passed with
/// Let access, other classes with Set access; class 0x1d is not handled.
#[cfg(test)]
pub(super) fn property_access_args(type_class: i32) -> Option<(i32, u32)> {
    if type_class == 9 {
        Some((1, 0))
    } else if type_class == 0x1d {
        None
    } else {
        Some((2, 0))
    }
}

/// Member kind 2 marks a bound type-library member.
#[cfg(test)]
pub(super) fn member_check_is_clear(word7: i32) -> Option<bool> {
    if word7 == 2 {
        None
    } else {
        Some(true)
    }
}

#[cfg(test)]
pub(super) fn is_dispatch_member(word7: i32) -> Option<bool> {
    match member_check_is_clear(word7) {
        Some(true) => Some(false),
        _ => None,
    }
}

#[cfg(test)]
pub(super) fn object_byval_let_is_noop() -> bool {
    true
}

pub(super) fn object_variable_needs_no_normalizing() -> bool {
    true
}

/// A ByRef argument whose type equals the parameter type binds without conversion.
#[cfg(test)]
pub(super) fn byref_binds_directly(
    node_type_tag: i32,
    requested_type_class: i32,
    word1_bit0_set: bool,
    n_flags: u32,
) -> Option<bool> {
    if node_type_tag == requested_type_class && word1_bit0_set && n_flags == 0x10 {
        Some(true)
    } else {
        None
    }
}

/// (opcode, type tag, high flags word, auxiliary record, links to source).
#[cfg(test)]
pub(super) fn dereference_node_shape(
    source_word1_high16: u16,
    source_word2: u32,
) -> (u16, u16, u16, [u32; 2], bool) {
    let opcode = 0x11u16;
    let type_tag = 0x17u16;
    let word1_high16 = source_word1_high16;
    let aux = [3u32, source_word2];
    let word4_points_back_to_source = true;
    (opcode, type_tag, word1_high16, aux, word4_points_back_to_source)
}

#[cfg(test)]
pub(super) fn variant_needs_no_normalizing(
    opcode: u16,
    byte5: u8,
) -> Option<bool> {
    if opcode == 0xf {
        return None;
    }
    if opcode == 0x6b || opcode == 0x6a {
        return None;
    }
    let clause_a = opcode != 0x60 || byte5 & 0x20 == 0;
    let clause_b = opcode != 0x69 || byte5 & 0x80 == 0;
    if clause_a && clause_b {
        Some(true)
    } else {
        None
    }
}

#[cfg(test)]
pub(super) fn is_unemitted_dereference(opcode: u16) -> Option<bool> {
    if opcode == 0x11 {
        Some(true)
    } else {
        None
    }
}

/// Argument type code; index 0x13 always reads as zero.
#[cfg(test)]
pub(super) fn argument_type_code(index: u8) -> u8 {
    if index == 0x13 {
        0
    } else {
        crate::tables::RT_ARG_COERCE_TYPE_CODE[index as usize]
    }
}

#[cfg(test)]
pub(super) fn type_code_for_parameter(param_ty: &VbaType) -> Option<u8> {
    match param_ty {
        VbaType::Integer | VbaType::String | VbaType::Object => Some(argument_type_code(0x13)),
        _ => None,
    }
}

#[cfg(test)]
pub(super) fn types_already_match(target_type: i32, node_type_tag: i32) -> Option<bool> {
    if !(0..28).contains(&node_type_tag) {
        return None;
    }
    let mut class = crate::tables::RT_TYPE_OFFSET[node_type_tag as usize];
    if class == 0xe {
        class = 7;
    }
    if target_type == class {
        Some(true)
    } else {
        None
    }
}

#[cfg(test)]
pub(super) fn needs_wrapper(opcode: u16, word1: u32) -> bool {
    let byte5 = ((word1 >> 8) & 0xff) as u8;
    (opcode == 0x60 && byte5 & 0x20 != 0) || (opcode == 0x69 && byte5 & 0x80 != 0) || opcode == 0x5e
}

#[cfg(test)]
pub(super) fn type_needs_no_normalizing(type_tag_high: i32) -> Option<bool> {
    if type_tag_high == 2 || type_tag_high > 9 {
        None
    } else {
        Some(true)
    }
}

#[cfg(test)]
#[path = "../tests/argcoerce_tests.rs"]
mod tests;
