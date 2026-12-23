//! The conversions between the types of the values a directive computes with, those of the
//! functions (`CInt`, `CDate`, ...) and those an operator makes of its operands.

use super::cond_compile::{
    format_currency, format_float, CcValue, ERR_DIVISION_BY_ZERO, ERR_INVALID_PROCEDURE_CALL, ERR_INVALID_USE_OF_NULL,
    ERR_OVERFLOW, ERR_TYPE_MISMATCH,
};
use super::cond_operators::ValueType;
use super::date_format::text_of_date;
use super::date_text::date_in_text;
use super::diagnostics::ERR_OBJECT_VARIABLE_NOT_SET;
use super::extended::{Extended, FloatStatus, DOUBLE_BITS, SINGLE_BITS};
use super::number_in_text::{
    text_to_boolean, text_to_byte, text_to_currency, text_to_double, text_to_integer, text_to_long, text_to_single,
    TextNumberError,
};

/// The lowest and the highest number that is a Date.
const FIRST_DATE: f64 = -657_434.999_999_999_9;
const LAST_DATE: f64 = 2_958_465.999_999_999_5;

/// A value while an expression is computed.
#[derive(Clone, Debug, PartialEq)]
pub enum Value {
    Byte(u8),
    Integer(i16),
    Long(i32),
    /// A Boolean by its number. It is not always 0 or -1: `True \ "True"` is a Boolean of 1.
    Boolean(i16),
    /// A Currency in ten-thousandths.
    Currency(i64),
    /// A Single, a Double or a Date. It keeps 64 significant bits until it is stored.
    Float(Extended),
    Text(String),
    /// A value that carries its type with it. `written` marks an operand of a comparison that
    /// had a type of its own before the comparison made it a Variant.
    Variant { value: CcValue, written: bool },
}

/// Who asks for a conversion.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Manner {
    /// An operator, or the directive itself.
    Operand,
    /// A comparison.
    Compared,
    /// A conversion function.
    Function,
}

/// The error that the floating-point arithmetic so far has earned.
pub fn check(status: &FloatStatus) -> Result<(), u32> {
    if status.divided_by_zero {
        Err(ERR_DIVISION_BY_ZERO)
    } else if status.overflowed {
        Err(ERR_OVERFLOW)
    } else {
        Ok(())
    }
}

/// `value`, stored as a Double.
pub fn stored_double(value: Extended, status: &mut FloatStatus) -> Result<f64, u32> {
    let stored = value.to_f64(status);
    check(status).map(|()| stored)
}

fn stored_single(value: Extended, status: &mut FloatStatus) -> Result<f32, u32> {
    let stored = value.to_f32(status);
    check(status).map(|()| stored)
}

pub fn text_error(error: TextNumberError) -> u32 {
    match error {
        TextNumberError::TypeMismatch => ERR_TYPE_MISMATCH,
        TextNumberError::Overflow => ERR_OVERFLOW,
    }
}

/// A result of type Date is a number that is a Date.
pub fn check_date(value: Extended) -> Result<(), u32> {
    use std::cmp::Ordering::{Greater, Less};
    let below = matches!(value.compare(Extended::from_f64(FIRST_DATE)), None | Some(Less));
    let above = matches!(value.compare(Extended::from_f64(LAST_DATE)), None | Some(Greater));
    if below || above { Err(ERR_OVERFLOW) } else { Ok(()) }
}

/// The Date that text stands for: a date or a time, or else a number that is a Date.
fn date_of_text(text: &str) -> Result<f64, u32> {
    if let Some(date) = date_in_text(text) {
        return Ok(date);
    }
    text_to_double(text).ok().filter(|number| check_date(Extended::from_f64(*number)).is_ok()).ok_or(ERR_TYPE_MISMATCH)
}

/// `units` ten-thousandths as a whole number, halves rounded to even.
fn whole_of_currency(units: i64) -> i64 {
    let (whole, rest) = (units.div_euclid(10_000), units.rem_euclid(10_000));
    whole + i64::from(rest > 5_000 || (rest == 5_000 && whole % 2 != 0))
}

/// The ten-thousandths of a floating-point number, halves rounded to even.
pub fn currency_of_float(value: Extended) -> Result<i64, u32> {
    let units = value.multiply(Extended::from_i64(10_000), &mut FloatStatus::default());
    units.to_i64().ok_or(ERR_OVERFLOW)
}

impl Value {
    pub fn variant(value: CcValue) -> Value {
        Value::Variant { value, written: false }
    }

    pub fn double(value: f64) -> Value {
        Value::Float(Extended::from_f64(value))
    }

    fn boolean(truth: bool) -> Value {
        Value::Boolean(if truth { -1 } else { 0 })
    }

    /// The value of a literal or a constant with the type it has, and `None` for one that only a
    /// Variant holds.
    pub fn typed(value: &CcValue) -> Option<(Value, ValueType)> {
        Some(match value {
            CcValue::Boolean(truth) => (Value::boolean(*truth), ValueType::Boolean),
            CcValue::Byte(n) => (Value::Byte(*n), ValueType::Byte),
            CcValue::Integer(n) => (Value::Integer(*n), ValueType::Integer),
            CcValue::Long(n) => (Value::Long(*n), ValueType::Long),
            CcValue::Single(n) => (Value::double(f64::from(*n)), ValueType::Single),
            CcValue::Double(n) => (Value::double(*n), ValueType::Double),
            CcValue::Currency(units) => (Value::Currency(*units), ValueType::Currency),
            CcValue::Date(n) => (Value::double(*n), ValueType::Date),
            CcValue::Str(text) => (Value::Text(text.clone()), ValueType::Text),
            CcValue::Empty | CcValue::Null | CcValue::Nothing | CcValue::Error(_) => return None,
        })
    }

    /// The number of a value that is neither text nor a Variant.
    pub fn number(&self) -> Extended {
        match self {
            Value::Byte(n) => Extended::from_i64(i64::from(*n)),
            Value::Integer(n) | Value::Boolean(n) => Extended::from_i64(i64::from(*n)),
            Value::Long(n) => Extended::from_i64(i64::from(*n)),
            Value::Currency(units) => Extended::from_currency(*units),
            Value::Float(n) => *n,
            Value::Text(_) | Value::Variant { .. } => unreachable!("no number by itself"),
        }
    }

    /// The number of a value that is not text, rounded to a whole one, halves to even.
    fn whole(&self, status: &FloatStatus) -> Result<i64, u32> {
        match self {
            Value::Byte(n) => Ok(i64::from(*n)),
            Value::Integer(n) | Value::Boolean(n) => Ok(i64::from(*n)),
            Value::Long(n) => Ok(i64::from(*n)),
            Value::Currency(units) => Ok(whole_of_currency(*units)),
            Value::Float(n) => check(status).and_then(|()| n.to_i64().ok_or(ERR_OVERFLOW)),
            Value::Text(_) | Value::Variant { .. } => unreachable!("no number by itself"),
        }
    }

    /// The value, of type `from`, converted to type `to`.
    pub fn convert(self, from: ValueType, to: ValueType, manner: Manner, status: &mut FloatStatus) -> Result<Value, u32> {
        if to == ValueType::Variant {
            return Ok(match self {
                Value::Variant { value, .. } => Value::variant(value),
                other => Value::Variant { value: other.into_variant(from, status)?, written: manner == Manner::Compared },
            });
        }
        if let Value::Variant { value, .. } = self {
            let converted = convert_variant(&value, to, manner)?;
            if manner == Manner::Function && matches!(to, ValueType::Single | ValueType::Double) {
                check(status)?;
            }
            return Ok(converted);
        }
        if from == to && !(manner == Manner::Function && matches!(to, ValueType::Single | ValueType::Double)) {
            return Ok(self);
        }
        match to {
            ValueType::Single | ValueType::Double => self.into_float(from, to, manner, status),
            ValueType::Text => self.into_text(from, status).map(Value::Text),
            ValueType::Date => match self {
                Value::Text(text) => date_of_text(&text).map(Value::double),
                number => {
                    let stored = Extended::from_f64(stored_double(number.number(), status)?);
                    check_date(stored).map(|()| Value::Float(stored))
                }
            },
            _ => self.into_exact(to, status),
        }
    }

    /// The value as a Single or a Double.
    fn into_float(self, from: ValueType, to: ValueType, manner: Manner, status: &mut FloatStatus) -> Result<Value, u32> {
        let number = match (&self, to) {
            (Value::Text(text), ValueType::Single) => Extended::from_f64(f64::from(text_to_single(text).map_err(text_error)?)),
            (Value::Text(text), _) => Extended::from_f64(text_to_double(text).map_err(text_error)?),
            (number, _) => number.number(),
        };
        let number = match (manner, from, to) {
            // A function stores what it gives, unless the type is the same already; then only
            // the bits the type does not have are dropped.
            (Manner::Function, ValueType::Single, ValueType::Single) => number.round_to(SINGLE_BITS),
            (Manner::Function, ValueType::Date, ValueType::Double) => number.round_to(DOUBLE_BITS),
            (Manner::Function, _, ValueType::Single) => Extended::from_f64(f64::from(stored_single(number, status)?)),
            (Manner::Function, _, _) => Extended::from_f64(stored_double(number, status)?),
            _ => number,
        };
        Ok(Value::Float(number))
    }

    /// The value as a Boolean, a Byte, an Integer, a Long or a Currency.
    fn into_exact(self, to: ValueType, status: &FloatStatus) -> Result<Value, u32> {
        if let Value::Text(text) = &self {
            return match to {
                ValueType::Byte => text_to_byte(text).map(Value::Byte),
                ValueType::Integer => text_to_integer(text).map(Value::Integer),
                ValueType::Long => text_to_long(text).map(Value::Long),
                ValueType::Currency => text_to_currency(text).map(Value::Currency),
                _ => text_to_boolean(text).map(Value::boolean),
            }
            .map_err(text_error);
        }
        match (to, &self) {
            // The low half of the number of a Boolean.
            (ValueType::Byte, Value::Boolean(n)) => Ok(Value::Byte(*n as u8)),
            (ValueType::Byte, _) => u8::try_from(self.whole(status)?).map(Value::Byte).map_err(|_| ERR_OVERFLOW),
            (ValueType::Integer, _) => i16::try_from(self.whole(status)?).map(Value::Integer).map_err(|_| ERR_OVERFLOW),
            (ValueType::Long, _) => i32::try_from(self.whole(status)?).map(Value::Long).map_err(|_| ERR_OVERFLOW),
            (ValueType::Currency, Value::Float(n)) => check(status).and_then(|()| currency_of_float(*n)).map(Value::Currency),
            // No whole number here has more than 32 bits.
            (ValueType::Currency, _) => Ok(Value::Currency(self.whole(status)? * 10_000)),
            (_, Value::Float(n)) => check(status).map(|()| Value::boolean(!n.is_zero())),
            (_, Value::Currency(units)) => Ok(Value::boolean(*units != 0)),
            (_, _) => Ok(Value::boolean(self.whole(status)? != 0)),
        }
    }

    fn into_text(self, from: ValueType, status: &mut FloatStatus) -> Result<String, u32> {
        text_of(&self.into_variant(from, status)?)
    }

    /// The value, of type `from`, as a Variant holds it.
    pub fn into_variant(self, from: ValueType, status: &mut FloatStatus) -> Result<CcValue, u32> {
        Ok(match self {
            Value::Byte(n) => CcValue::Byte(n),
            Value::Integer(n) => CcValue::Integer(n),
            Value::Long(n) => CcValue::Long(n),
            Value::Boolean(n) => CcValue::Boolean(n != 0),
            Value::Currency(units) => CcValue::Currency(units),
            Value::Float(n) => match from {
                ValueType::Single => CcValue::Single(stored_single(n, status)?),
                ValueType::Date => CcValue::Date(stored_double(n, status)?),
                _ => CcValue::Double(stored_double(n, status)?),
            },
            Value::Text(text) => CcValue::Str(text),
            Value::Variant { value, .. } => value,
        })
    }
}

/// The value a Variant holds, converted to type `to`, which is not Variant.
fn convert_variant(value: &CcValue, to: ValueType, manner: Manner) -> Result<Value, u32> {
    let mut status = FloatStatus::default();
    let function = Manner::Function;
    match value {
        CcValue::Nothing => Err(ERR_OBJECT_VARIABLE_NOT_SET),
        CcValue::Null => Err(ERR_INVALID_USE_OF_NULL),
        // Only a function reads the number of an error value, and there is no Date in it.
        CcValue::Error(_) if manner != Manner::Function || to == ValueType::Date => Err(ERR_TYPE_MISMATCH),
        CcValue::Error(number) if to == ValueType::Text => Ok(Value::Text(format!("Error {number}"))),
        CcValue::Error(number) => Value::Long(*number).convert(ValueType::Long, to, function, &mut status),
        CcValue::Empty if to == ValueType::Text => Ok(Value::Text(String::new())),
        CcValue::Empty => Value::Integer(0).convert(ValueType::Integer, to, function, &mut status),
        _ => {
            let Some((typed, from)) = Value::typed(value) else { return Err(ERR_TYPE_MISMATCH) };
            let converted = typed.convert(from, to, function, &mut status);
            // A number beyond the Dates is no overflow here, as it is for a number that has a
            // type of its own.
            if to == ValueType::Date { converted.map_err(|_| ERR_TYPE_MISMATCH) } else { converted }
        }
    }
}

/// The text of what a Variant holds, where it stands for a part of a text.
pub fn text_of(value: &CcValue) -> Result<String, u32> {
    Ok(match value {
        CcValue::Empty => String::new(),
        CcValue::Boolean(truth) => (if *truth { "True" } else { "False" }).to_string(),
        CcValue::Byte(n) => n.to_string(),
        CcValue::Integer(n) => n.to_string(),
        CcValue::Long(n) => n.to_string(),
        CcValue::Single(n) => format_float(f64::from(*n), 7),
        CcValue::Double(n) => format_float(*n, 15),
        CcValue::Currency(units) => format_currency(*units),
        CcValue::Date(n) => return text_of_date(*n).ok_or(ERR_INVALID_PROCEDURE_CALL),
        CcValue::Str(text) => text.clone(),
        CcValue::Null => return Err(ERR_INVALID_USE_OF_NULL),
        CcValue::Nothing => return Err(ERR_OBJECT_VARIABLE_NOT_SET),
        CcValue::Error(_) => return Err(ERR_TYPE_MISMATCH),
    })
}
