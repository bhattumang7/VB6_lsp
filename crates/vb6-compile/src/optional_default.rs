//! The defaults of `Optional` parameters as a class member's description holds them.

use encoding_rs::Encoding;
use vb6_sema::frontend::ast::AstLit;
use vb6_sema::sema::{ParamDefault, VbaType};
use vb6_typelib::write::Value;

use crate::class_method::{MethodParameter, ParameterShape};
use crate::compile::{encode, CompileError};

const VT_EMPTY: u16 = 0;
const VT_NULL: u16 = 1;
const VT_I2: u16 = 2;
const VT_I4: u16 = 3;
const VT_R4: u16 = 4;
const VT_R8: u16 = 5;
const VT_CY: u16 = 6;
const VT_DATE: u16 = 7;
const VT_BSTR: u16 = 8;
const VT_BOOL: u16 = 11;
const VT_VARIANT: u16 = 12;
/// What the count of optional `Variant` parameters is for a `ParamArray`.
const PARAM_ARRAY: u8 = 0x3F;

/// The value of `default`, `None` for one that is not implemented: one that is not known,
/// `Nothing`, or a `Byte`.
pub(crate) fn declared_default(default: &ParamDefault) -> Option<Value> {
    let ParamDefault::Value { vba_type, value } = default else {
        return None;
    };
    if *vba_type == VbaType::Byte {
        return None;
    }
    Some(match value {
        AstLit::Int(n) if *vba_type == VbaType::Long => Value::Integer(VT_I4, i64::from(*n)),
        AstLit::Int(n) => Value::Integer(VT_I2, i64::from(*n)),
        AstLit::Long(n) => Value::Integer(VT_I4, i64::from(*n)),
        AstLit::Bool(set) => Value::Integer(VT_BOOL, if *set { -1 } else { 0 }),
        AstLit::Single(n) => Value::Single(*n),
        AstLit::Double(n) => Value::Double(*n),
        AstLit::Currency(n) => Value::Integer(VT_CY, *n),
        AstLit::Date(n) => Value::Date(*n),
        AstLit::Str(text) => Value::String(text.to_string()),
        AstLit::Empty => Value::Empty,
        AstLit::Null => Value::Null,
    })
}

/// How many of the last `Optional` parameters are `Variant`s without a default, or
/// [`PARAM_ARRAY`] for a procedure with a `ParamArray`.
pub(crate) fn optional_variants(parameters: &[MethodParameter]) -> u8 {
    if parameters.iter().any(|parameter| parameter.shape == ParameterShape::ParamArray) {
        return PARAM_ARRAY;
    }
    let mut count: u8 = 0;
    for parameter in parameters.iter().filter(|parameter| parameter.optional) {
        let plain = parameter.default.is_none() && parameter.ty.automation == VT_VARIANT;
        count = if plain { count.saturating_add(1) } else { 0 };
    }
    count.min(PARAM_ARRAY)
}

/// Adds `value` to `out` as its type and then its bytes.
fn store(value: &Value, code_page: &'static Encoding, out: &mut Vec<u8>) -> Result<(), CompileError> {
    let mut typed = |vt: u16, bytes: &[u8]| {
        out.extend_from_slice(&vt.to_le_bytes());
        out.extend_from_slice(bytes);
    };
    match value {
        Value::Empty => typed(VT_EMPTY, &[]),
        Value::Null => typed(VT_NULL, &[]),
        Value::Integer(vt @ (VT_I2 | VT_BOOL), n) => typed(*vt, &(*n as i16).to_le_bytes()),
        Value::Integer(vt @ VT_I4, n) => typed(*vt, &(*n as i32).to_le_bytes()),
        Value::Integer(vt @ VT_CY, n) => typed(*vt, &n.to_le_bytes()),
        Value::Single(n) => typed(VT_R4, &n.to_le_bytes()),
        Value::Double(n) => typed(VT_R8, &n.to_le_bytes()),
        Value::Date(n) => typed(VT_DATE, &n.to_le_bytes()),
        Value::String(text) => {
            let bytes = encode(text, code_page)?;
            let length = u16::try_from(bytes.len())
                .map_err(|_| crate::compile::Unsupported::Name { name: text.clone() })?;
            typed(VT_BSTR, &length.to_le_bytes());
            out.extend_from_slice(&bytes);
            // The text is padded to a whole number of words.
            out.resize(out.len() + bytes.len() % 2, 0);
        }
        other => unreachable!("no declaration writes the default {other:?}"),
    }
    Ok(())
}

/// The constants of a description: each default, with an empty value for each `Optional`
/// parameter without one that comes before it. `None` when no parameter has a default.
pub fn default_constants(
    parameters: &[MethodParameter],
    code_page: &'static Encoding,
) -> Result<Option<Vec<Vec<u8>>>, CompileError> {
    let mut stored = Vec::new();
    let mut without_default = 0;
    for parameter in parameters.iter().filter(|parameter| parameter.optional) {
        let Some(default) = &parameter.default else {
            without_default += 1;
            continue;
        };
        for _ in 0..without_default {
            store(&Value::Empty, code_page, &mut stored)?;
        }
        without_default = 0;
        store(default, code_page, &mut stored)?;
    }
    Ok((!stored.is_empty()).then(|| vec![stored]))
}
