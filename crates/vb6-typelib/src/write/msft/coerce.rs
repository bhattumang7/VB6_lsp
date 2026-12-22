//! Converting an `Optional` default to the type of its parameter.

use super::records::*;
use super::{Desc, MsftError, Value};

/// What a number default is converted from.
#[derive(Clone, Copy)]
enum Number {
    Whole(i64),
    Real(f64),
}

impl Number {
    /// The number a default holds, at the width of its own type.
    fn of(value: &Value) -> Option<Number> {
        Some(match *value {
            Value::Integer(VT_I2 | VT_BOOL, n) => Number::Whole(i64::from(n as i16)),
            Value::Integer(VT_I4, n) => Number::Whole(i64::from(n as i32)),
            Value::Integer(VT_UI1, n) => Number::Whole(i64::from(n as u8)),
            Value::Single(r) => Number::Real(f64::from(r)),
            Value::Double(r) | Value::Date(r) => Number::Real(r),
            _ => return None,
        })
    }

    fn real(self) -> f64 {
        match self {
            Number::Whole(n) => n as f64,
            Number::Real(r) => r,
        }
    }

    fn is_zero(self) -> bool {
        match self {
            Number::Whole(n) => n == 0,
            Number::Real(r) => r == 0.0,
        }
    }

    /// The nearest whole number in `low..=high`, halves going to the even one. A real number is
    /// accepted up to half below `low` and less than half above `high`.
    fn whole(self, low: i64, high: i64) -> Option<i64> {
        match self {
            Number::Whole(n) => (low..=high).contains(&n).then_some(n),
            Number::Real(r) => {
                (r >= low as f64 - 0.5 && r < high as f64 + 0.5).then(|| r.round_ties_even() as i64)
            }
        }
    }

    /// The number of ten-thousandths, rounding the exact product, halves going to the even one.
    fn currency(self) -> Option<i64> {
        let r = match self {
            Number::Whole(n) => return n.checked_mul(10_000),
            Number::Real(r) if r.is_finite() => r,
            Number::Real(_) => return None,
        };
        let bits = r.to_bits();
        let exponent = (bits >> 52 & 0x7ff) as i32;
        let fraction = bits & ((1 << 52) - 1);
        let (mantissa, exponent) = match exponent {
            0 => (fraction, -1074),
            _ => (fraction | 1 << 52, exponent - 1075),
        };
        let product = i128::from(mantissa) * 10_000;
        let magnitude = if exponent >= 0 {
            // A number this large is already out of range.
            if exponent > 11 {
                return None;
            }
            product << exponent
        } else if exponent < -120 {
            0
        } else {
            let shift = -exponent;
            let half = 1i128 << (shift - 1);
            let rest = product & ((1i128 << shift) - 1);
            let quotient = product >> shift;
            quotient + i128::from(rest > half || (rest == half && quotient & 1 == 1))
        };
        i64::try_from(if r < 0.0 { -magnitude } else { magnitude }).ok()
    }
}

/// The dates a `Date` can hold lie between these.
const DATE_AFTER: f64 = -657_435.0;
const DATE_BEFORE: f64 = 2_958_466.0;
const SINGLE_LIMIT: f64 = 3.402_823_567_797_336_6e38;

/// The value stored for a default given as `value` to a parameter of type `desc`, whose plain
/// type is `mix`.
pub(super) fn default_value(
    value: &Value,
    desc: &Desc,
    mix: u16,
    type_index: usize,
) -> Result<Stored, MsftError> {
    let mismatch = || MsftError::TypeMismatch(type_index);
    let overflow = || MsftError::Overflow(type_index);
    let kept = || Ok(Stored::Value(value.clone()));
    // No default suits a C string.
    if let Desc::Simple(VT_LPSTR | VT_LPWSTR) = desc {
        return Err(mismatch());
    }
    match mix {
        MIX_CARRAY => return Err(mismatch()),
        MIX_COMPOSITE => return kept(),
        _ => {}
    }
    let target = mix & !VT_BYREF;
    let source = match value {
        Value::Empty => VT_EMPTY,
        Value::Null => VT_NULL,
        Value::Date(_) => VT_DATE,
        Value::Integer(vt, _) => *vt,
        Value::Single(_) => VT_R4,
        Value::Double(_) => VT_R8,
        Value::String(_) => VT_BSTR,
        Value::Decimal(_) => VT_DECIMAL,
        Value::FileTime(_) => VT_FILETIME,
    };
    if matches!(target, VT_EMPTY | VT_VARIANT) || (source == target && target != VT_ERROR) {
        // An object value is `Nothing` whatever its tag; that is checked when it is stored.
        return kept();
    }
    let unread =
        || -> ! { unimplemented!("convert a default of variant type {source} to type {target}") };
    match target {
        // A reference or string can only default to nothing, given as zero.
        VT_DISPATCH | VT_UNKNOWN | VT_BSTR => {
            let zero = match *value {
                Value::Integer(VT_DISPATCH | VT_UNKNOWN, n) => n == 0,
                _ => {
                    let number = Number::of(value).unwrap_or_else(|| unread());
                    number
                        .whole(i32::MIN.into(), i32::MAX.into())
                        .ok_or_else(overflow)?
                        == 0
                }
            };
            if !zero {
                return Err(mismatch());
            }
            Ok(match target {
                VT_BSTR => Stored::NullString,
                _ => Stored::Value(Value::Integer(target, 0)),
            })
        }
        VT_ERROR => match *value {
            Value::Integer(VT_ERROR, _) => Err(mismatch()),
            Value::Integer(VT_I4, n) => Ok(Stored::Value(Value::Integer(VT_ERROR, n))),
            _ => unread(),
        },
        VT_UI1 | VT_I2 | VT_I4 | VT_BOOL | VT_R4 | VT_R8 | VT_CY | VT_DATE => {
            let number = Number::of(value).unwrap_or_else(|| unread());
            let whole = |low: i64, high: i64| {
                let n = number.whole(low, high).ok_or_else(overflow)?;
                Ok(Stored::Value(Value::Integer(target, n)))
            };
            match target {
                // `True` is all bits set, which a byte keeps as 255.
                VT_UI1 if source == VT_BOOL => {
                    let byte = if number.is_zero() { 0 } else { 255 };
                    Ok(Stored::Value(Value::Integer(VT_UI1, byte)))
                }
                VT_UI1 => whole(0, u8::MAX.into()),
                VT_I2 => whole(i16::MIN.into(), i16::MAX.into()),
                VT_I4 => whole(i32::MIN.into(), i32::MAX.into()),
                VT_BOOL => {
                    let set = if number.is_zero() { 0 } else { -1 };
                    Ok(Stored::Value(Value::Integer(VT_BOOL, set)))
                }
                VT_R4 => {
                    let r = number.real();
                    // Not a number is out of range too.
                    if !(-SINGLE_LIMIT..=SINGLE_LIMIT).contains(&r) {
                        return Err(overflow());
                    }
                    Ok(Stored::Value(Value::Single(r as f32)))
                }
                VT_R8 => Ok(Stored::Value(Value::Double(number.real()))),
                VT_CY => {
                    let n = number.currency().ok_or_else(overflow)?;
                    Ok(Stored::Value(Value::Integer(VT_CY, n)))
                }
                _ => {
                    let r = number.real();
                    if !(r > DATE_AFTER && r < DATE_BEFORE) {
                        return Err(overflow());
                    }
                    Ok(Stored::Value(Value::Date(r)))
                }
            }
        }
        VT_HRESULT => Err(MsftError::BadType(target)),
        _ => unread(),
    }
}
