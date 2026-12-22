//! How the text of a designer line is read, which depends on the property's type.
//! A text that does not read as its type is an error of the form, whether or not a
//! later line replaces it.

use super::class::Syntax;

/// The colours `QBColor(0)` to `QBColor(15)` stand for.
const BASIC_COLORS: [i32; 16] = [
    0x000000, 0x800000, 0x008000, 0x808000, 0x000080, 0x800080, 0x008080, 0xC0C0C0, 0x808080,
    0xFF0000, 0x00FF00, 0xFFFF00, 0x0000FF, 0xFF00FF, 0x00FFFF, 0xFFFFFF,
];
/// The most bytes a number with a fraction may take.
const LONGEST_SINGLE: usize = 31;
/// The most characters a `Char(n)` measure may count.
const MOST_CHARACTERS: i32 = 400;

fn blank(c: char) -> bool {
    c == ' ' || c == '\t'
}

/// A whole number: decimal with an optional minus sign, or `&H` hexadecimal or `&O`
/// octal of up to 32 bits, with an optional `&` behind the digits. Blanks may stand
/// around it. A text without digits is zero.
pub fn integer(text: &str) -> Option<i32> {
    let text = text.trim_start_matches(blank);
    let (radix, limit, negative, digits) = if let Some(rest) = text.strip_prefix('&') {
        let radix = match rest.chars().next()? {
            'H' | 'h' => 16,
            'O' | 'o' => 8,
            _ => return None,
        };
        (radix, u32::MAX, false, &rest[1..])
    } else if let Some(rest) = text.strip_prefix('-') {
        (10, 1 << 31, true, rest)
    } else {
        (10, i32::MAX as u32, false, text)
    };
    let mut number: u32 = 0;
    let mut has_digits = false;
    let mut ended = false;
    let mut suffixed = false;
    for c in digits.chars() {
        if blank(c) {
            ended |= has_digits;
        } else if c == '&' && has_digits && !ended && !suffixed {
            suffixed = true;
        } else {
            let digit = c.to_digit(radix)?;
            if ended {
                return None;
            }
            number = number.checked_mul(radix)?.checked_add(digit)?;
            if number > limit {
                return None;
            }
            has_digits = true;
        }
    }
    let number = number as i32;
    Some(if negative {
        number.wrapping_neg()
    } else {
        number
    })
}

/// A whole number that fits 16 bits.
pub fn short(text: &str) -> Option<i16> {
    i16::try_from(integer(text)?).ok()
}

/// `True`, `False`, or a 16-bit number that is not zero for true.
pub fn boolean(text: &str) -> Option<bool> {
    if text.eq_ignore_ascii_case("True") {
        Some(true)
    } else if text.eq_ignore_ascii_case("False") {
        Some(false)
    } else {
        short(text).map(|n| n != 0)
    }
}

/// A colour: a whole number, or `QBColor(n)`.
pub fn color(text: &str) -> Option<i32> {
    match strip_word(text, "QBColor(") {
        Some(rest) => usize::try_from(leading_count(rest))
            .ok()
            .and_then(|n| BASIC_COLORS.get(n).copied()),
        None => integer(text),
    }
}

/// The count of a `Char(n)` measure, `None` for a text of another form, and
/// `Some(None)` for a count out of range.
pub fn characters(text: &str) -> Option<Option<i32>> {
    let rest = strip_word(text, "Char(")?;
    Some(Some(leading_count(rest)).filter(|n| (0..=MOST_CHARACTERS).contains(n)))
}

fn strip_word<'a>(text: &'a str, word: &str) -> Option<&'a str> {
    let head = text.get(..word.len())?;
    head.eq_ignore_ascii_case(word).then(|| &text[word.len()..])
}

/// The number the next three characters at most start with.
fn leading_count(text: &str) -> i32 {
    let text: String = text.chars().take(3).collect();
    let text = text.trim_start();
    let (sign, digits) = match text.strip_prefix('-') {
        Some(rest) => (-1, rest),
        None => (1, text.strip_prefix('+').unwrap_or(text)),
    };
    sign * digits
        .chars()
        .map_while(|c| c.to_digit(10))
        .fold(0, |n, d| n * 10 + d as i32)
}

/// A number with a fraction, in single precision. Only digits, signs, a point and
/// an exponent may follow the leading blanks; the number is the longest one the text
/// starts with, or zero. A number too large or too small for single precision is an
/// error.
pub fn single(text: &str) -> Option<f32> {
    let text = text.trim_start_matches(' ');
    let allowed = |c: char| c.is_ascii_digit() || "+-.eE".contains(c);
    if text.len() > LONGEST_SINGLE || !text.chars().all(allowed) {
        return None;
    }
    let number: f64 = (1..=text.len())
        .rev()
        .find_map(|end| text[..end].parse().ok())
        .unwrap_or(0.0);
    let narrow = number as f32;
    let inexact = f64::from(narrow) != number;
    let too_small = number != 0.0 && inexact && narrow.abs() < f32::MIN_POSITIVE;
    (narrow.is_finite() && !too_small).then_some(narrow)
}

/// Whether a line holding `text`, and no reference into a companion file, reads as a
/// value of this type. `Char(n)` measures are replaced by numbers before.
pub fn reads(syntax: Syntax, text: &str) -> bool {
    match syntax {
        Syntax::Ignored => true,
        Syntax::Text => text.len() >= 2 && text.starts_with('"') && text.ends_with('"'),
        Syntax::Byte => short(text).is_some_and(|n| (0..=255).contains(&n)),
        Syntax::Int => short(text).is_some(),
        Syntax::Long => integer(text).is_some(),
        Syntax::Bool => boolean(text).is_some(),
        Syntax::Color => color(text).is_some(),
        Syntax::Single | Syntax::X | Syntax::Y | Syntax::Width | Syntax::Height => {
            single(text).is_some()
        }
        // An empty text is -1; a number below zero is refused.
        Syntax::Index => text.trim().is_empty() || short(text).is_some_and(|n| n >= 0),
        Syntax::Picture | Syntax::Other => false,
    }
}
