//! The operators on Variants: a constant reached by name, `Empty`, `Null`, what `CVar` gives,
//! and every result with such an operand.
//!
//! The type of the result depends on the values. A whole number that outgrows its type takes
//! the next one instead of overflowing, and `Null` makes most results `Null`. Numbers are
//! Doubles here, not the longer numbers of typed arithmetic.

use std::cmp::Ordering;

use super::cond_compile::{CcValue, ERR_DIVISION_BY_ZERO, ERR_INVALID_PROCEDURE_CALL, ERR_OVERFLOW, ERR_TYPE_MISMATCH};
use super::cond_conversions::{currency_of_float, text_error, text_of};
use super::cond_operators::{BinaryOp, UnaryOp};
use super::diagnostics::{ERR_INVALID_PATTERN, ERR_OBJECT_REQUIRED, ERR_OBJECT_VARIABLE_NOT_SET};
use super::extended::{power, Extended, FloatStatus};
use super::like_pattern::like_ignoring_case;
use super::number_in_text::{text_to_boolean, text_to_currency, text_to_double, text_to_long, TextNumberError};
use super::text_order::compare_ignoring_case;

/// The largest result that arithmetic on Singles leaves a Single.
const LARGEST_SINGLE: f64 = 3.402_823_466_385_29e38;
/// The numbers that arithmetic leaves a Date lie between these two.
const BELOW_DATES: f64 = -657_435.0;
const ABOVE_DATES: f64 = 2_958_466.0;

/// An operand of a comparison: what it holds, and whether it had a type of its own before.
#[derive(Clone, Copy)]
pub struct Compared<'a> {
    pub value: &'a CcValue,
    pub written: bool,
}

/// Applies an operator other than a comparison.
pub fn binary(op: BinaryOp, left: &CcValue, right: &CcValue) -> Result<CcValue, u32> {
    match op {
        BinaryOp::Add => add(left, right),
        BinaryOp::Sub => subtract(left, right),
        BinaryOp::Mul => multiply(left, right),
        BinaryOp::Div => divide(left, right),
        BinaryOp::Pow => raise(left, right),
        BinaryOp::Cat => concatenate(left, right),
        BinaryOp::Like => like(left, right),
        BinaryOp::Is => is_same_object(left, right),
        _ => whole_operation(op, left, right),
    }
}

pub fn unary(op: UnaryOp, value: &CcValue) -> Result<CcValue, u32> {
    match op {
        UnaryOp::Not => complement(value),
        UnaryOp::Negate => negate(value),
        UnaryOp::Abs => absolute(value),
        UnaryOp::Int => whole_part(value, f64::floor, |units| units.div_euclid(10_000)),
        UnaryOp::Fix => whole_part(value, f64::trunc, |units| units / 10_000),
        UnaryOp::Sgn => unreachable!("the sign is taken of a Double"),
        UnaryOp::Len => length(value, 1),
        UnaryOp::LenB => length(value, 2),
    }
}

// ── Arithmetic ───────────────────────────────────────────────────────────────

/// A number as arithmetic takes it. A Boolean is an Integer, and text a Double.
#[derive(Clone, Copy, PartialEq)]
enum Number {
    Byte(u8),
    Integer(i16),
    Long(i32),
    Single(f32),
    Double(f64),
    /// In ten-thousandths.
    Currency(i64),
    Date(f64),
}

impl Number {
    /// The number of a value that is neither `Null`, `Empty`, an error value nor an object.
    fn of(value: &CcValue) -> Result<Number, u32> {
        Ok(match value {
            CcValue::Boolean(truth) => Number::Integer(if *truth { -1 } else { 0 }),
            CcValue::Byte(n) => Number::Byte(*n),
            CcValue::Integer(n) => Number::Integer(*n),
            CcValue::Long(n) => Number::Long(*n),
            CcValue::Single(n) => Number::Single(*n),
            CcValue::Double(n) => Number::Double(*n),
            CcValue::Currency(units) => Number::Currency(*units),
            CcValue::Date(n) => Number::Date(*n),
            CcValue::Str(text) => Number::Double(text_to_double(text).map_err(text_error)?),
            CcValue::Empty | CcValue::Null | CcValue::Nothing | CcValue::Error(_) => return Err(ERR_TYPE_MISMATCH),
        })
    }

    fn into_value(self) -> CcValue {
        match self {
            Number::Byte(n) => CcValue::Byte(n),
            Number::Integer(n) => CcValue::Integer(n),
            Number::Long(n) => CcValue::Long(n),
            Number::Single(n) => CcValue::Single(n),
            Number::Double(n) => CcValue::Double(n),
            Number::Currency(units) => CcValue::Currency(units),
            Number::Date(n) => CcValue::Date(n),
        }
    }

    fn as_double(self) -> f64 {
        match self {
            Number::Byte(n) => f64::from(n),
            Number::Integer(n) => f64::from(n),
            Number::Long(n) => f64::from(n),
            Number::Single(n) => f64::from(n),
            Number::Double(n) | Number::Date(n) => n,
            Number::Currency(units) => double_of_currency(units),
        }
    }

    /// The number when it is a Byte, an Integer or a Long.
    fn as_whole(self) -> Option<i64> {
        match self {
            Number::Byte(n) => Some(i64::from(n)),
            Number::Integer(n) => Some(i64::from(n)),
            Number::Long(n) => Some(i64::from(n)),
            _ => None,
        }
    }

    /// The number as a Currency.
    fn as_currency(self) -> Result<i64, u32> {
        match (self, self.as_whole()) {
            (Number::Currency(units), _) => Ok(units),
            (_, Some(whole)) => Ok(whole * 10_000),
            _ => currency_of_float(Extended::from_f64(self.as_double())),
        }
    }

    /// Whether arithmetic with a Single leaves a Single.
    fn suits_single(self) -> bool {
        matches!(self, Number::Byte(_) | Number::Integer(_) | Number::Single(_))
    }
}

fn double_of_currency(units: i64) -> f64 {
    Extended::from_currency(units).to_f64(&mut FloatStatus::default())
}

/// What an operator does before it looks at numbers: error values come first, then `Null`,
/// then objects.
fn settled_by_kind(left: &CcValue, right: &CcValue) -> Option<Result<CcValue, u32>> {
    let either = |wanted: fn(&CcValue) -> bool| wanted(left) || wanted(right);
    if either(|v| matches!(v, CcValue::Error(_))) {
        Some(Err(ERR_TYPE_MISMATCH))
    } else if either(|v| matches!(v, CcValue::Null)) {
        Some(Ok(CcValue::Null))
    } else if either(|v| matches!(v, CcValue::Nothing)) {
        Some(Err(ERR_TYPE_MISMATCH))
    } else {
        None
    }
}

fn double_result(n: f64) -> Result<CcValue, u32> {
    if n.is_finite() { Ok(CcValue::Double(n)) } else { Err(ERR_OVERFLOW) }
}

/// A result of arithmetic on Singles, which stays one while it is not too large.
fn single_result(n: f64) -> CcValue {
    if n.abs() <= LARGEST_SINGLE { CcValue::Single(n as f32) } else { CcValue::Double(n) }
}

/// A result of arithmetic on Dates: a Double beyond the Dates.
fn date_result(n: f64) -> Result<CcValue, u32> {
    if n > BELOW_DATES && n < ABOVE_DATES { Ok(CcValue::Date(n)) } else { double_result(n) }
}

/// A whole result, in the narrowest type from Integer on that holds it.
fn integer_result(n: i64) -> CcValue {
    i16::try_from(n).map_or_else(|_| long_result(n), CcValue::Integer)
}

fn long_result(n: i64) -> CcValue {
    i32::try_from(n).map_or(CcValue::Double(n as f64), CcValue::Long)
}

/// The result `n` of adding, subtracting or multiplying two whole numbers.
fn whole_result(a: Number, b: Number, n: i64) -> CcValue {
    match (a, b) {
        (Number::Byte(_), Number::Byte(_)) => u8::try_from(n).map_or_else(|_| integer_result(n), CcValue::Byte),
        (Number::Long(_), _) | (_, Number::Long(_)) => long_result(n),
        _ => integer_result(n),
    }
}

fn currency_result(units: Option<i64>) -> Result<CcValue, u32> {
    units.map(CcValue::Currency).ok_or(ERR_OVERFLOW)
}

fn add(left: &CcValue, right: &CcValue) -> Result<CcValue, u32> {
    if let Some(result) = settled_by_kind(left, right) {
        return result;
    }
    match (left, right) {
        (CcValue::Empty, CcValue::Empty) => Ok(CcValue::Integer(0)),
        // Nothing added leaves the other operand, text included; a Boolean becomes a number.
        (CcValue::Empty, CcValue::Boolean(_)) => Number::of(right).map(Number::into_value),
        (CcValue::Boolean(_), CcValue::Empty) => Number::of(left).map(Number::into_value),
        (CcValue::Empty, other) | (other, CcValue::Empty) => Ok(other.clone()),
        (CcValue::Str(a), CcValue::Str(b)) => Ok(CcValue::Str(format!("{a}{b}"))),
        _ => sum(left, right, 1.0),
    }
}

/// `left + sign * right` of two operands with a number each.
fn sum(left: &CcValue, right: &CcValue, sign: f64) -> Result<CcValue, u32> {
    let (a, b) = operands_beside_currency(left, right)?;
    let whole_sign = if sign < 0.0 { -1 } else { 1 };
    if let (Some(x), Some(y)) = (a.as_whole(), b.as_whole()) {
        return Ok(whole_result(a, b, x + whole_sign * y));
    }
    let doubles = || a.as_double() + sign * b.as_double();
    match (a, b) {
        (Number::Date(_), Number::Date(_)) if sign < 0.0 => double_result(doubles()),
        (Number::Date(_), _) | (_, Number::Date(_)) => date_result(doubles()),
        (Number::Currency(_), _) | (_, Number::Currency(_)) => {
            let (x, y) = (a.as_currency()?, b.as_currency()?);
            currency_result(if sign < 0.0 { x.checked_sub(y) } else { x.checked_add(y) })
        }
        _ if a.suits_single() && b.suits_single() => Ok(single_result(doubles())),
        _ => double_result(doubles()),
    }
}

/// The numbers of two operands. Beside a Currency text is read as a Currency.
fn operands_beside_currency(left: &CcValue, right: &CcValue) -> Result<(Number, Number), u32> {
    let read = |value: &CcValue, other: &CcValue| match (value, other) {
        (CcValue::Str(text), CcValue::Currency(_)) => text_to_currency(text).map(Number::Currency).map_err(text_error),
        _ => Number::of(value),
    };
    Ok((read(left, right)?, read(right, left)?))
}

/// Text read as a Double, and any other value as it is: subtraction, multiplication and
/// division read text before they look at what the other operand is.
fn text_as_double(value: &CcValue) -> Result<CcValue, u32> {
    match value {
        CcValue::Str(text) => text_to_double(text).map(CcValue::Double).map_err(text_error),
        other => Ok(other.clone()),
    }
}

fn subtract(left: &CcValue, right: &CcValue) -> Result<CcValue, u32> {
    let beside_currency = |value: &CcValue| matches!(value, CcValue::Currency(_));
    let left = &if beside_currency(right) { left.clone() } else { text_as_double(left)? };
    let right = &if beside_currency(left) { right.clone() } else { text_as_double(right)? };
    if let Some(result) = settled_by_kind(left, right) {
        return result;
    }
    match (left, right) {
        (CcValue::Empty, CcValue::Empty) => Ok(CcValue::Integer(0)),
        (CcValue::Empty, _) => negate(right),
        (_, CcValue::Empty) => Number::of(left).map(Number::into_value),
        _ => sum(left, right, -1.0),
    }
}

fn multiply(left: &CcValue, right: &CcValue) -> Result<CcValue, u32> {
    let (left, right) = (text_as_double(left)?, text_as_double(right)?);
    if let Some(result) = settled_by_kind(&left, &right) {
        return result;
    }
    let (a, b) = match (&left, &right) {
        (CcValue::Empty, CcValue::Empty) => return Ok(CcValue::Integer(0)),
        (CcValue::Empty, other) | (other, CcValue::Empty) => return Number::of(other).map(zero_like),
        _ => (Number::of(&left)?, Number::of(&right)?),
    };
    if let (Some(x), Some(y)) = (a.as_whole(), b.as_whole()) {
        return Ok(whole_result(a, b, x * y));
    }
    let doubles = || a.as_double() * b.as_double();
    match (a, b) {
        (Number::Currency(x), Number::Currency(y)) => currency_result(currency_product(x, y)),
        (Number::Currency(units), other) | (other, Number::Currency(units)) => match other.as_whole() {
            Some(whole) => currency_result(units.checked_mul(whole)),
            None => double_result(doubles()),
        },
        _ if a.suits_single() && b.suits_single() => Ok(single_result(doubles())),
        _ => double_result(doubles()),
    }
}

/// Zero times a number: a zero of its type, a Double for a Date.
fn zero_like(other: Number) -> CcValue {
    match other {
        Number::Byte(_) => CcValue::Byte(0),
        Number::Integer(_) => CcValue::Integer(0),
        Number::Long(_) => CcValue::Long(0),
        Number::Single(_) => CcValue::Single(0.0),
        Number::Currency(_) => CcValue::Currency(0),
        Number::Double(_) | Number::Date(_) => CcValue::Double(0.0),
    }
}

/// The product of two Currencies, halves of the last place rounded to even.
pub fn currency_product(a: i64, b: i64) -> Option<i64> {
    let product = i128::from(a) * i128::from(b);
    let (whole, rest) = (product.div_euclid(10_000), product.rem_euclid(10_000));
    i64::try_from(whole + i128::from(rest > 5_000 || (rest == 5_000 && whole % 2 != 0))).ok()
}

fn divide(left: &CcValue, right: &CcValue) -> Result<CcValue, u32> {
    let (left, right) = (text_as_double(left)?, text_as_double(right)?);
    if let Some(result) = settled_by_kind(&left, &right) {
        return result;
    }
    // `Empty` is the Integer zero.
    let number = |value: &CcValue| if *value == CcValue::Empty { Ok(Number::Integer(0)) } else { Number::of(value) };
    let (a, b) = (number(&left)?, number(&right)?);
    let (x, y) = (a.as_double(), b.as_double());
    if y == 0.0 {
        return Err(if x == 0.0 { ERR_OVERFLOW } else { ERR_DIVISION_BY_ZERO });
    }
    let one_is_single = matches!(a, Number::Single(_)) || matches!(b, Number::Single(_));
    if one_is_single && a.suits_single() && b.suits_single() {
        return Ok(single_result(x / y));
    }
    double_result(x / y)
}

/// `x ^ y` of two Doubles.
pub fn power_of(x: f64, y: f64) -> Result<f64, u32> {
    if x == 0.0 {
        return match y.partial_cmp(&0.0) {
            Some(Ordering::Greater) => Ok(0.0),
            Some(Ordering::Equal) => Ok(1.0),
            _ => Err(ERR_INVALID_PROCEDURE_CALL),
        };
    }
    if x < 0.0 && y.trunc() != y {
        return Err(ERR_INVALID_PROCEDURE_CALL);
    }
    let result = power(x, y);
    if result.is_finite() { Ok(result) } else { Err(ERR_OVERFLOW) }
}

fn raise(left: &CcValue, right: &CcValue) -> Result<CcValue, u32> {
    let double = |value: &CcValue| match value {
        CcValue::Null => Ok(None),
        CcValue::Empty => Ok(Some(0.0)),
        other => Number::of(other).map(|number| Some(number.as_double())),
    };
    match (double(left)?, double(right)?) {
        (Some(x), Some(y)) => power_of(x, y).map(CcValue::Double),
        _ => Ok(CcValue::Null),
    }
}

// ── Whole numbers ────────────────────────────────────────────────────────────

/// An operand of `\`, `Mod` and the operators that work bit by bit.
#[derive(Clone, Copy, PartialEq)]
enum Whole {
    Null,
    Boolean(bool),
    Byte(u8),
    Integer(i16),
    Long(i32),
}

impl Whole {
    /// Every number but a Byte, an Integer and a Boolean is rounded to a Long. Text that is no
    /// Long may still be a Boolean.
    fn of(value: &CcValue) -> Result<Whole, u32> {
        Ok(match value {
            CcValue::Null => Whole::Null,
            CcValue::Empty => Whole::Integer(0),
            CcValue::Boolean(truth) => Whole::Boolean(*truth),
            CcValue::Byte(n) => Whole::Byte(*n),
            CcValue::Integer(n) => Whole::Integer(*n),
            CcValue::Long(n) => Whole::Long(*n),
            CcValue::Str(text) => match text_to_long(text) {
                Ok(n) => Whole::Long(n),
                Err(TextNumberError::TypeMismatch) => Whole::Boolean(text_to_boolean(text).map_err(text_error)?),
                Err(TextNumberError::Overflow) => return Err(ERR_OVERFLOW),
            },
            CcValue::Nothing | CcValue::Error(_) => return Err(ERR_TYPE_MISMATCH),
            CcValue::Single(_) | CcValue::Double(_) | CcValue::Currency(_) | CcValue::Date(_) => {
                let number = match value {
                    CcValue::Currency(units) => Extended::from_currency(*units),
                    _ => Extended::from_f64(Number::of(value)?.as_double()),
                };
                let whole = number.to_i64().and_then(|n| i32::try_from(n).ok());
                Whole::Long(whole.ok_or(ERR_OVERFLOW)?)
            }
        })
    }

    /// The bits, a Byte without a sign. `None` for `Null`.
    fn bits(self) -> Option<i32> {
        Some(match self {
            Whole::Null => return None,
            Whole::Boolean(truth) => -i32::from(truth),
            Whole::Byte(n) => i32::from(n),
            Whole::Integer(n) => i32::from(n),
            Whole::Long(n) => n,
        })
    }

    fn into_value(self) -> CcValue {
        match self {
            Whole::Null => CcValue::Null,
            Whole::Boolean(truth) => CcValue::Boolean(truth),
            Whole::Byte(n) => CcValue::Byte(n),
            Whole::Integer(n) => CcValue::Integer(n),
            Whole::Long(n) => CcValue::Long(n),
        }
    }

    /// The lowest bits of `bits` in the type of this operand.
    fn with_bits(self, bits: i32) -> Whole {
        match self {
            Whole::Null => Whole::Null,
            Whole::Boolean(_) => Whole::Boolean(bits as i16 != 0),
            Whole::Byte(_) => Whole::Byte(bits as u8),
            Whole::Integer(_) => Whole::Integer(bits as i16),
            Whole::Long(_) => Whole::Long(bits),
        }
    }
}

fn whole_operation(op: BinaryOp, left: &CcValue, right: &CcValue) -> Result<CcValue, u32> {
    let (a, b) = (Whole::of(left)?, Whole::of(right)?);
    let (Some(x), Some(y)) = (a.bits(), b.bits()) else { return Ok(with_null(op, a, b).into_value()) };
    if matches!(op, BinaryOp::IDiv | BinaryOp::Mod) {
        return whole_division(op, (a, x), (b, y));
    }
    let bits = match op {
        BinaryOp::And => x & y,
        BinaryOp::Or => x | y,
        BinaryOp::Xor => x ^ y,
        BinaryOp::Eqv => !(x ^ y),
        _ => !x | y,
    };
    Ok(common_type(a, b).with_bits(bits).into_value())
}

/// An operand that has the type of the result: that of both, or a Long beside a Long, and an
/// Integer for any other two.
fn common_type(a: Whole, b: Whole) -> Whole {
    match (a, b) {
        (Whole::Boolean(_), Whole::Boolean(_)) | (Whole::Byte(_), Whole::Byte(_)) => a,
        (Whole::Long(_), _) | (_, Whole::Long(_)) => Whole::Long(0),
        _ => Whole::Integer(0),
    }
}

/// The result with a `Null`: the other operand where it alone decides, otherwise `Null`.
fn with_null(op: BinaryOp, a: Whole, b: Whole) -> Whole {
    let decided = match (op, a.bits(), b.bits()) {
        (BinaryOp::And, Some(0), _) => a,
        (BinaryOp::And, _, Some(0)) => b,
        (BinaryOp::Or, Some(bits), _) if bits != 0 => a,
        (BinaryOp::Or | BinaryOp::Imp, _, Some(bits)) if bits != 0 => b,
        (BinaryOp::Imp, Some(bits), _) => a.with_bits(!bits),
        _ => return Whole::Null,
    };
    // The bits may all be clear once they are turned over.
    if op == BinaryOp::Imp && decided.bits() == Some(0) { Whole::Null } else { decided }
}

fn whole_division(op: BinaryOp, (a, x): (Whole, i32), (b, y): (Whole, i32)) -> Result<CcValue, u32> {
    if y == 0 {
        return Err(ERR_DIVISION_BY_ZERO);
    }
    let (x, y) = (i64::from(x), i64::from(y));
    let result = if op == BinaryOp::IDiv { x / y } else { x % y };
    match common_type(a, b) {
        Whole::Byte(_) => Ok(CcValue::Byte(result as u8)),
        // The one quotient of two Longs that is no Long.
        Whole::Long(_) => i32::try_from(result).map(CcValue::Long).map_err(|_| ERR_OVERFLOW),
        _ => Ok(integer_result(result)),
    }
}

fn complement(value: &CcValue) -> Result<CcValue, u32> {
    let operand = Whole::of(value)?;
    Ok(operand.bits().map_or(Whole::Null, |bits| operand.with_bits(!bits)).into_value())
}

// ── One operand ──────────────────────────────────────────────────────────────

/// The number of the operand of a function or a minus sign, `None` for `Null`. `Empty` is the
/// Integer zero.
fn single_operand(value: &CcValue) -> Result<Option<Number>, u32> {
    match value {
        CcValue::Null => Ok(None),
        CcValue::Empty => Ok(Some(Number::Integer(0))),
        other => Number::of(other).map(Some),
    }
}

fn negate(value: &CcValue) -> Result<CcValue, u32> {
    Ok(match single_operand(value)? {
        None => CcValue::Null,
        Some(Number::Byte(n)) => CcValue::Integer(-i16::from(n)),
        Some(Number::Integer(n)) => integer_result(-i64::from(n)),
        Some(Number::Long(n)) => long_result(-i64::from(n)),
        Some(Number::Single(n)) => CcValue::Single(-n),
        Some(Number::Double(n)) => CcValue::Double(-n),
        Some(Number::Currency(units)) => return currency_result(units.checked_neg()),
        Some(Number::Date(n)) => return date_result(-n),
    })
}

fn absolute(value: &CcValue) -> Result<CcValue, u32> {
    Ok(match single_operand(value)? {
        None => CcValue::Null,
        Some(Number::Byte(n)) => CcValue::Byte(n),
        Some(Number::Integer(n)) => integer_result(i64::from(n).abs()),
        Some(Number::Long(n)) => long_result(i64::from(n).abs()),
        Some(Number::Single(n)) => CcValue::Single(n.abs()),
        Some(Number::Double(n)) => CcValue::Double(n.abs()),
        Some(Number::Currency(units)) => return currency_result(units.checked_abs()),
        Some(Number::Date(n)) => CcValue::Date(n.abs()),
    })
}

/// `Int` or `Fix`: `of_double` and `of_currency` give the whole part of a number and of
/// ten-thousandths.
fn whole_part(value: &CcValue, of_double: fn(f64) -> f64, of_currency: fn(i64) -> i64) -> Result<CcValue, u32> {
    Ok(match single_operand(value)? {
        None => CcValue::Null,
        Some(Number::Single(n)) => CcValue::Single(of_double(f64::from(n)) as f32),
        Some(Number::Double(n)) => CcValue::Double(of_double(n)),
        Some(Number::Date(n)) => CcValue::Date(of_double(n)),
        Some(Number::Currency(units)) => return currency_result(of_currency(units).checked_mul(10_000)),
        Some(whole) => whole.into_value(),
    })
}

/// The characters of the text of a value, each `width` long.
fn length(value: &CcValue, width: i32) -> Result<CcValue, u32> {
    if *value == CcValue::Null {
        return Ok(CcValue::Null);
    }
    Ok(CcValue::Long(text_length(&text_of(value)?) * width))
}

pub fn text_length(text: &str) -> i32 {
    // The text of a directive is no longer than its line.
    text.encode_utf16().count() as i32
}

// ── Text ─────────────────────────────────────────────────────────────────────

/// `Null` counts as no text, unless both operands are `Null`.
fn concatenate(left: &CcValue, right: &CcValue) -> Result<CcValue, u32> {
    if (left, right) == (&CcValue::Null, &CcValue::Null) {
        return Ok(CcValue::Null);
    }
    let text = |value: &CcValue| match value {
        CcValue::Null => Ok(String::new()),
        CcValue::Nothing => Err(ERR_TYPE_MISMATCH),
        other => text_of(other),
    };
    Ok(CcValue::Str(text(left)? + &text(right)?))
}

/// `Like` of two texts.
pub fn matches_pattern(text: &str, pattern: &str) -> Result<bool, u32> {
    like_ignoring_case(text, pattern).map_err(|_| ERR_INVALID_PATTERN)
}

fn like(left: &CcValue, right: &CcValue) -> Result<CcValue, u32> {
    let text = |value: &CcValue| match value {
        CcValue::Null => Ok(None),
        other => text_of(other).map(Some),
    };
    match (text(left)?, text(right)?) {
        (Some(text), Some(pattern)) => matches_pattern(&text, &pattern).map(CcValue::Boolean),
        _ => Ok(CcValue::Null),
    }
}

// ── Comparison ───────────────────────────────────────────────────────────────

/// The only object a directive knows is `Nothing`.
fn is_same_object(left: &CcValue, right: &CcValue) -> Result<CcValue, u32> {
    if (left, right) == (&CcValue::Nothing, &CcValue::Nothing) { Ok(CcValue::TRUE) } else { Err(ERR_OBJECT_REQUIRED) }
}

/// How two values compare; `None` when one of them is `Null`.
pub fn compare(left: Compared, right: Compared) -> Result<Option<Ordering>, u32> {
    use CcValue::{Empty, Error, Nothing, Null, Str};
    Ok(Some(match (left.value, right.value) {
        (Nothing, _) | (_, Nothing) => return Err(ERR_OBJECT_VARIABLE_NOT_SET),
        (Error(a), Error(b)) => a.cmp(b),
        (Error(_), _) | (_, Error(_)) => return Err(ERR_TYPE_MISMATCH),
        (Null, _) | (_, Null) => return Ok(None),
        (Empty, Empty) => Ordering::Equal,
        (Empty, Str(text)) => compare_ignoring_case("", text),
        (Str(text), Empty) => compare_ignoring_case(text, ""),
        (Str(a), Str(b)) => compare_ignoring_case(a, b),
        (Str(text), _) => compare_with_text(right, text, left.written)?.reverse(),
        (_, Str(text)) => compare_with_text(left, text, right.written)?,
        // A Boolean beside a Byte is the lowest byte of its number.
        (CcValue::Boolean(a), CcValue::Byte(b)) => low_byte(*a).cmp(b),
        (CcValue::Byte(a), CcValue::Boolean(b)) => a.cmp(&low_byte(*b)),
        _ => {
            let number = |value: &CcValue| if *value == Empty { Ok(Number::Integer(0)) } else { Number::of(value) };
            compare_numbers(number(left.value)?, number(right.value)?)
        }
    }))
}

fn low_byte(truth: bool) -> u8 {
    if truth { 255 } else { 0 }
}

fn compare_doubles(a: f64, b: f64) -> Ordering {
    a.partial_cmp(&b).unwrap_or(Ordering::Equal)
}

fn compare_numbers(a: Number, b: Number) -> Ordering {
    match (a, b) {
        (Number::Currency(units), other) => compare_currency(units, other),
        (other, Number::Currency(units)) => compare_currency(units, other).reverse(),
        // A Double is rounded to the Single it meets.
        (Number::Single(x), Number::Double(y) | Number::Date(y)) => compare_doubles(f64::from(x), f64::from(y as f32)),
        (Number::Double(x) | Number::Date(x), Number::Single(y)) => compare_doubles(f64::from(x as f32), f64::from(y)),
        _ => compare_doubles(a.as_double(), b.as_double()),
    }
}

/// A Currency against any number: the number is rounded to ten-thousandths.
fn compare_currency(units: i64, other: Number) -> Ordering {
    match other.as_whole() {
        Some(whole) => units.cmp(&(whole * 10_000)),
        None => match other {
            Number::Currency(other) => units.cmp(&other),
            _ => compare_units(units, Extended::from_f64(other.as_double())),
        },
    }
}

/// The ten-thousandths `units` against a floating-point number, rounded to ten-thousandths. A
/// number too large for a Currency is compared like any other.
pub fn compare_units(units: i64, number: Extended) -> Ordering {
    match currency_of_float(number) {
        Ok(other) => units.cmp(&other),
        Err(_) if number.is_negative() => Ordering::Greater,
        Err(_) => Ordering::Less,
    }
}

/// A number against text. The one that was written out takes on the kind of the other: text
/// makes a text of the number, and a number has the text read as its own type. When neither
/// was written out every number is less than any text.
fn compare_with_text(number: Compared, text: &str, text_written: bool) -> Result<Ordering, u32> {
    if text_written {
        return Ok(compare_ignoring_case(&text_of(number.value)?, text));
    }
    if !number.written {
        return Ok(Ordering::Less);
    }
    let as_number = match number.value {
        CcValue::Boolean(truth) => text_to_boolean(text).map(|other| other.cmp(truth)),
        CcValue::Currency(units) => text_to_currency(text).map(|other| units.cmp(&other)),
        // Text is a Date too when it is a number that is one.
        CcValue::Date(date) => match super::date_text::date_in_text(text) {
            Some(other) => Ok(compare_doubles(*date, other)),
            None => text_to_double(text).and_then(|other| {
                let is_date = other > BELOW_DATES && other < ABOVE_DATES;
                if is_date { Ok(compare_doubles(*date, other)) } else { Err(TextNumberError::Overflow) }
            }),
        },
        other => {
            let number = Number::of(other)?.as_double();
            text_to_double(text).map(|other| compare_doubles(number, other))
        }
    };
    // Text that the type cannot hold lies above the number, unless it is a number below zero.
    Ok(as_number.unwrap_or_else(|_| match text_to_double(text) {
        Ok(other) if other < 0.0 => Ordering::Greater,
        _ => Ordering::Less,
    }))
}
