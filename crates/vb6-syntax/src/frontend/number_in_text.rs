//! The number that text stands for where it is used as a number: `"1,000" * 2`, `CInt("&HFF")`,
//! `Const c As Long = "12"`.
//!
//! Text is either `&` with hexadecimal or octal digits, or a decimal number that may have a sign,
//! brackets, dollar signs and blanks around it. Each type reads the text by itself instead of
//! converting the Double of the text: a type has its own count of significant digits, rounds the
//! digits as they are written, and has its own ranges for hexadecimal and octal digits.

use super::number_text::{
    currency_magnitude, double_value, double_value_of_digits, whole_value, NumberProblem, DOUBLE_DIGITS, EXPONENT_LIMIT,
};

/// Significant digits read for a Single, an Integer or a Byte.
const SHORT_DIGITS: usize = 12;
/// Significant digits read for a Long.
const LONG_DIGITS: usize = 11;
/// Significant hexadecimal or octal digits read for a Currency.
const CURRENCY_RADIX_DIGITS: usize = 21;
/// Hexadecimal or octal digits a Currency may have, whatever their value.
const CURRENCY_WHOLE_DIGITS: usize = 15;
/// Digits before the point that a Long, and an Integer or a Byte, may have. A zero is held to
/// it too: `0E10` is a zero of eleven digits.
const LONG_WHOLE_DIGITS: i64 = 10;
const INTEGER_WHOLE_DIGITS: i64 = 20;

/// Why text has no value as a number.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TextNumberError {
    /// The text is not written as a number.
    TypeMismatch,
    /// The type cannot hold the number.
    Overflow,
}

impl From<NumberProblem> for TextNumberError {
    fn from(problem: NumberProblem) -> Self {
        match problem {
            NumberProblem::NotANumber => TextNumberError::TypeMismatch,
            NumberProblem::TooLarge => TextNumberError::Overflow,
        }
    }
}

/// The Double that `text` stands for.
pub fn text_to_double(text: &str) -> Result<f64, TextNumberError> {
    match Written::read(text)? {
        Written::Radix(digits) => Ok(digits.signed(DOUBLE_DIGITS)? as f64),
        Written::Decimal { negative, digits } => {
            let value = double_value(&digits)?;
            Ok(if negative { -value } else { value })
        }
    }
}

/// The Single that `text` stands for.
pub fn text_to_single(text: &str) -> Result<f32, TextNumberError> {
    let value = match Written::read(text)? {
        Written::Radix(digits) => digits.signed(SHORT_DIGITS)? as f64,
        Written::Decimal { negative, digits } => {
            let value = double_value_of_digits(&digits, SHORT_DIGITS)?;
            if negative { -value } else { value }
        }
    };
    // A number that rounds to the largest Single is that Single.
    let value = value as f32;
    if value.is_finite() { Ok(value) } else { Err(TextNumberError::Overflow) }
}

/// The Long that `text` stands for, halves rounded to even.
pub fn text_to_long(text: &str) -> Result<i32, TextNumberError> {
    match Written::read(text)? {
        Written::Radix(digits) => {
            let pattern = u32::try_from(digits.value(LONG_DIGITS)?).map_err(|_| TextNumberError::Overflow)?;
            Ok(pattern as i32)
        }
        Written::Decimal { negative, digits } => {
            let value = signed_whole_value(negative, &digits, LONG_DIGITS, LONG_WHOLE_DIGITS)?;
            i32::try_from(value).map_err(|_| TextNumberError::Overflow)
        }
    }
}

/// The Integer that `text` stands for, halves rounded to even.
pub fn text_to_integer(text: &str) -> Result<i16, TextNumberError> {
    match Written::read(text)? {
        Written::Radix(digits) => match digits.value(SHORT_DIGITS)? {
            // Up to 16 bits are the pattern of an Integer, and so are the lowest 16 of a Long
            // that an Integer holds. More than 32 bits lose all but the lowest 16.
            value @ (0..=0xFFFF | 0xFFFF_8000..) => Ok(value as i16),
            _ => Err(TextNumberError::Overflow),
        },
        Written::Decimal { negative, digits } => {
            let value = signed_whole_value(negative, &digits, SHORT_DIGITS, INTEGER_WHOLE_DIGITS)?;
            i16::try_from(value).map_err(|_| TextNumberError::Overflow)
        }
    }
}

/// The Byte that `text` stands for: the Integer it stands for, when that lies between 0 and 255.
pub fn text_to_byte(text: &str) -> Result<u8, TextNumberError> {
    u8::try_from(text_to_integer(text)?).map_err(|_| TextNumberError::Overflow)
}

/// The Currency that `text` stands for, in ten-thousandths, halves rounded to even.
pub fn text_to_currency(text: &str) -> Result<i64, TextNumberError> {
    let units = match Written::read(text)? {
        Written::Radix(digits) => {
            let value = digits.signed(CURRENCY_RADIX_DIGITS)?;
            if digits.significant.len() > CURRENCY_WHOLE_DIGITS {
                return Err(TextNumberError::Overflow);
            }
            i128::from(value) * 10_000
        }
        Written::Decimal { negative, digits } => {
            let units = currency_magnitude(&digits)?;
            if negative { -units } else { units }
        }
    };
    i64::try_from(units).map_err(|_| TextNumberError::Overflow)
}

/// The Boolean that `text` stands for: `True` or `False` in any case, `#TRUE#` or `#FALSE#` in
/// capitals, all without blanks around them, or a number, which is True unless it is zero.
pub fn text_to_boolean(text: &str) -> Result<bool, TextNumberError> {
    let word = before_nul(text);
    if word == "#TRUE#" || word.eq_ignore_ascii_case("True") {
        return Ok(true);
    }
    if word == "#FALSE#" || word.eq_ignore_ascii_case("False") {
        return Ok(false);
    }
    Ok(text_to_double(text)? != 0.0)
}

fn signed_whole_value(negative: bool, digits: &str, keep: usize, most: i64) -> Result<i64, TextNumberError> {
    let value = whole_value(digits, keep, most)?;
    Ok(if negative { -value } else { value })
}

/// Text ends at its first NUL character.
fn before_nul(text: &str) -> &str {
    text.split('\0').next().unwrap_or_default()
}

/// A blank that may stand around a number.
fn is_blank(c: char) -> bool {
    c.is_whitespace() || c == '\u{180e}'
}

/// The dollar sign, its full-width form, and the commercial minus sign, which is taken for one.
fn is_dollar(c: char) -> bool {
    matches!(c, '$' | '\u{ff04}' | '\u{2052}')
}

/// A number as it is written in text.
enum Written<'a> {
    Radix(RadixDigits<'a>),
    /// Digits with at most one point, then possibly `e`, a sign and the digits of an exponent.
    Decimal { negative: bool, digits: String },
}

/// The digits after `&H`, `&O` or `&`.
struct RadixDigits<'a> {
    bits_per_digit: usize,
    /// The digits without the zeros before them; none are left of a zero.
    significant: &'a str,
}

impl<'a> Written<'a> {
    fn read(text: &'a str) -> Result<Self, TextNumberError> {
        let text = before_nul(text).trim_start_matches(is_blank);
        match text.strip_prefix('&') {
            // Nothing but blanks may follow the digits.
            Some(rest) => RadixDigits::read(rest.trim_end_matches(is_blank)).map(Written::Radix),
            None => read_decimal(text),
        }
    }
}

impl<'a> RadixDigits<'a> {
    fn read(text: &'a str) -> Result<Self, TextNumberError> {
        let (bits_per_digit, digits) = match text.strip_prefix(['h', 'H']) {
            Some(digits) => (4, digits),
            None => (3, text.strip_prefix(['o', 'O']).unwrap_or(text)),
        };
        if digits.is_empty() || !digits.chars().all(|c| c.is_digit(1 << bits_per_digit)) {
            return Err(TextNumberError::TypeMismatch);
        }
        Ok(Self { bits_per_digit, significant: digits.trim_start_matches('0') })
    }

    /// The value of the digits. More than `keep` of them are not a number.
    fn value(&self, keep: usize) -> Result<u64, TextNumberError> {
        let length = self.significant.len();
        if length > keep {
            return Err(TextNumberError::TypeMismatch);
        }
        if length * self.bits_per_digit > 64 {
            return Err(TextNumberError::Overflow);
        }
        let digits = self.significant.chars().filter_map(|c| c.to_digit(1 << self.bits_per_digit));
        Ok(digits.fold(0, |value, digit| (value << self.bits_per_digit) | u64::from(digit)))
    }

    /// The value of the digits as a signed number of 32 bits when it fits them, and otherwise of 64.
    fn signed(&self, keep: usize) -> Result<i64, TextNumberError> {
        let value = self.value(keep)?;
        Ok(u32::try_from(value).map_or(value as i64, |pattern| i64::from(pattern as i32)))
    }
}

/// Reads a decimal number that starts at `text`, which has no blanks before it.
fn read_decimal(text: &str) -> Result<Written<'_>, TextNumberError> {
    let (mut signs, rest) = read_signs_before(text)?;
    let mut digits = String::new();
    let rest = read_mantissa(rest, &mut digits);
    let rest = read_exponent(rest, &mut digits)?;
    signs.read_after(rest)?;
    Ok(Written::Decimal { negative: signs.negative, digits })
}

/// The signs and brackets seen around a number.
#[derive(Default)]
struct Signs {
    /// A sign or an opening bracket was seen; no other may follow.
    given: bool,
    negative: bool,
    /// A bracket is open.
    open: bool,
}

/// Reads what may stand before the first digit, or before a point that a digit follows at once:
/// blanks, one dollar sign, and one sign or opening bracket, in any order.
fn read_signs_before(text: &str) -> Result<(Signs, &str), TextNumberError> {
    let mut signs = Signs::default();
    let mut dollar = false;
    for (at, c) in text.char_indices() {
        match c {
            '0'..='9' => return Ok((signs, &text[at..])),
            '.' if text[at + 1..].starts_with(|c: char| c.is_ascii_digit()) => return Ok((signs, &text[at..])),
            '+' | '-' | '(' if !signs.given => {
                signs = Signs { given: true, negative: c != '+', open: c == '(' };
            }
            _ if is_blank(c) => {}
            _ if is_dollar(c) && !dollar => dollar = true,
            _ => return Err(TextNumberError::TypeMismatch),
        }
    }
    Err(TextNumberError::TypeMismatch)
}

impl Signs {
    /// Reads what follows the last digit up to the end of the text: blanks, dollar signs, the
    /// closing bracket, and one sign when there was neither a sign nor a bracket before.
    fn read_after(&mut self, text: &str) -> Result<(), TextNumberError> {
        for c in text.chars() {
            match c {
                ')' if self.open => self.open = false,
                '+' | '-' if !self.given => {
                    self.given = true;
                    self.negative = c == '-';
                }
                _ if is_blank(c) || is_dollar(c) => {}
                _ => return Err(TextNumberError::TypeMismatch),
            }
        }
        if self.open { Err(TextNumberError::TypeMismatch) } else { Ok(()) }
    }
}

/// Moves digits and one point from the start of `text` to `digits` and returns the rest of the
/// text. Commas may stand anywhere after the first digit and mean nothing.
fn read_mantissa<'a>(text: &'a str, digits: &mut String) -> &'a str {
    let mut point = false;
    for (at, c) in text.char_indices() {
        match c {
            '0'..='9' => digits.push(c),
            ',' => {}
            '.' if !point => {
                point = true;
                digits.push(c);
            }
            _ => return &text[at..],
        }
    }
    ""
}

/// Moves an exponent, `E` or `D` with an optional sign and digits, from the start of `text` to
/// `digits` and returns the rest of the text. A letter that no digits follow is no exponent.
fn read_exponent<'a>(text: &'a str, digits: &mut String) -> Result<&'a str, TextNumberError> {
    let Some(after_letter) = text.strip_prefix(['e', 'E', 'd', 'D']) else { return Ok(text) };
    let unsigned = after_letter.strip_prefix(['+', '-']).unwrap_or(after_letter);
    let end = unsigned.find(|c: char| !c.is_ascii_digit()).unwrap_or(unsigned.len());
    if end == 0 {
        return Ok(text);
    }
    let mut value = 0;
    for digit in unsigned[..end].bytes() {
        // The digit is left over, and text with anything left over is no number.
        if value >= EXPONENT_LIMIT {
            return Err(TextNumberError::TypeMismatch);
        }
        value = value * 10 + i64::from(digit - b'0');
    }
    digits.push('e');
    if after_letter.starts_with('-') {
        digits.push('-');
    }
    digits.push_str(&unsigned[..end]);
    Ok(&unsigned[end..])
}
