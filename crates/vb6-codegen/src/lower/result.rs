//! How a procedure returns and how a call of it leaves its result.

use vb6_sema::frontend::ast::ProcKind;
use vb6_sema::sema::{BoundModule, BoundProc, VbaType};

use super::LowerErrorKind;

/// The kind of value a `Function` or `Property Get` returns.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum ResultKind {
    Byte,
    /// `Integer` or `Boolean`.
    Word,
    /// `Long` or an enum.
    Long,
    Single,
    /// `Double` or `Date`.
    Double,
    Currency,
    Variant,
    String,
    /// An object or class reference.
    Object,
    Array,
}

impl ResultKind {
    /// The kind of `proc`'s result; `None` for a procedure without one.
    pub(super) fn of(module: &BoundModule, proc: &BoundProc) -> Result<Option<Self>, LowerErrorKind> {
        if !matches!(proc.kind, ProcKind::Function | ProcKind::PropGet) {
            return Ok(None);
        }
        Ok(Some(match &proc.ret_type {
            VbaType::Byte => Self::Byte,
            VbaType::Integer | VbaType::Boolean => Self::Word,
            VbaType::Long => Self::Long,
            VbaType::Single => Self::Single,
            VbaType::Double | VbaType::Date => Self::Double,
            VbaType::Currency => Self::Currency,
            VbaType::Variant => Self::Variant,
            VbaType::String => Self::String,
            VbaType::Object => Self::Object,
            VbaType::Array(_) => Self::Array,
            // A record declared here hides a class of the same name.
            VbaType::UserDefined(sym) if module.type_decls.iter().any(|d| d.sym_id == *sym) => {
                return Err(LowerErrorKind::UnsupportedType)
            }
            VbaType::UserDefined(sym) if module.enum_decls.iter().any(|d| d.sym_id == *sym) => {
                Self::Long
            }
            VbaType::UserDefined(sym) if module.class_field_info.contains_key(sym) => Self::Object,
            // A record result is not implemented.
            VbaType::UserDefined(_) | VbaType::Decimal | VbaType::Any => {
                return Err(LowerErrorKind::UnsupportedType)
            }
        }))
    }

    /// The result is written through a pointer the caller passes ahead of the
    /// arguments.
    pub(super) fn by_reference(self) -> bool {
        matches!(self, Self::Variant)
    }

    /// The call instruction for a procedure with this result. A result passed
    /// back through a pointer leaves nothing on the stack, as a `Sub` does.
    pub(super) fn call_opcode(self) -> &'static [u8] {
        match self {
            Self::Byte => &[0xfe, 0x20],
            Self::Word | Self::String | Self::Object => &[0x0b],
            Self::Long | Self::Array => &[0x5e],
            Self::Single | Self::Double | Self::Variant => &[0x0a],
            Self::Currency => &[0x0c],
        }
    }
}

/// The instruction that leaves a procedure, handing back `result`.
pub(super) fn exit_code(result: Option<ResultKind>) -> &'static [u8] {
    use ResultKind as K;
    match result {
        None | Some(K::Long | K::String | K::Object | K::Array) => &[0x14],
        Some(K::Byte) => &[0xfc, 0xcc],
        Some(K::Word) => &[0x15],
        Some(K::Single) => &[0x16],
        Some(K::Double) => &[0x17],
        Some(K::Currency) => &[0x18],
        // The operand is the number of bytes copied to the caller's pointer.
        Some(K::Variant) => &[0xfd, 0x95, 0x10, 0x00],
    }
}
