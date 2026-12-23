//! The values of conditional-compilation constants (`#Const`, `#If`), the texts of numbers, and
//! the project's conditional-compilation arguments.
//!
//! A constant is a Variant: it holds a value together with its type. What operators and
//! functions make of values is in `cond_program`.

/// The error numbers an evaluation raises.
pub const ERR_OVERFLOW: u32 = 6;
pub const ERR_INVALID_PROCEDURE_CALL: u32 = 5;
pub const ERR_DIVISION_BY_ZERO: u32 = 11;
pub const ERR_TYPE_MISMATCH: u32 = 13;
pub const ERR_INVALID_USE_OF_NULL: u32 = 94;
/// A call of something other than a built-in function (`Variable not defined`).
pub const ERR_VARIABLE_NOT_DEFINED: u32 = 0x9caf;

/// A conditional-compilation value.
#[derive(Debug, Clone, PartialEq)]
pub enum CcValue {
    Empty,
    Null,
    Nothing,
    Boolean(bool),
    Byte(u8),
    Integer(i16),
    Long(i32),
    Single(f32),
    Double(f64),
    /// A Currency value in ten-thousandths.
    Currency(i64),
    Date(f64),
    Str(String),
    /// An error value (`CVErr`).
    Error(i32),
}

impl CcValue {
    pub const TRUE: CcValue = CcValue::Boolean(true);
    pub const FALSE: CcValue = CcValue::Boolean(false);
}

pub(crate) fn round_half_even(n: f64) -> f64 {
    let r = n.round();
    if (n - n.trunc()).abs() == 0.5 && r % 2.0 != 0.0 {
        r - n.signum()
    } else {
        r
    }
}

/// A Double (Single) as `&` shows it: at most `sig` significant digits, scientific
/// below 1E-4 or from 1E`sig`.
pub(crate) fn format_float(d: f64, sig: usize) -> String {
    if d == 0.0 {
        return "0".into();
    }
    if !d.is_finite() {
        return non_finite_text(d);
    }
    let sci = format!("{:.*e}", sig - 1, d);
    let (mant, exp) = sci.split_once('e').unwrap();
    let exp: i32 = exp.parse().unwrap();
    let sign = if mant.starts_with('-') { "-" } else { "" };
    let digits: String = mant.chars().filter(|c| c.is_ascii_digit()).collect();
    let digits = digits.trim_end_matches('0');
    let digits = if digits.is_empty() { "0" } else { digits };
    if exp < -4 || exp >= sig as i32 {
        let m = if digits.len() > 1 { format!("{}.{}", &digits[..1], &digits[1..]) } else { digits.to_string() };
        return format!("{sign}{m}E{}{:02}", if exp < 0 { '-' } else { '+' }, exp.abs());
    }
    positional_digits(sign, digits, exp)
}

fn non_finite_text(d: f64) -> String {
    if d.is_nan() {
        "NaN".into()
    } else if d > 0.0 {
        "1.#INF".into()
    } else {
        "-1.#INF".into()
    }
}

/// The significant `digits` laid out without an exponent, the first at the power `exp` of ten.
fn positional_digits(sign: &str, digits: &str, exp: i32) -> String {
    if exp < 0 {
        return format!("{sign}0.{}{digits}", "0".repeat((-exp - 1) as usize));
    }
    let int_len = exp as usize + 1;
    if digits.len() <= int_len {
        format!("{sign}{digits}{}", "0".repeat(int_len - digits.len()))
    } else {
        format!("{sign}{}.{}", &digits[..int_len], &digits[int_len..])
    }
}

pub(crate) fn format_currency(c: i64) -> String {
    let whole = c / 10_000;
    let frac = (c % 10_000).abs();
    let sign = if c < 0 && whole == 0 { "-" } else { "" };
    if frac == 0 {
        format!("{sign}{whole}")
    } else {
        format!("{sign}{whole}.{}", format!("{frac:04}").trim_end_matches('0'))
    }
}

/// Why the project's conditional-compilation arguments are refused.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ConstantDeclarationsError {
    /// The text is not written as the project format requires ("Invalid syntax for constant
    /// declarations").
    InvalidSyntax,
    /// The text is 1024 characters or longer ("Fixed or static data can't be larger than 64K").
    DataTooLarge,
}

/// The longest argument text, in 16-bit units, that is read at all.
const MAX_ARGUMENT_UNITS: usize = 1023;

/// A blank in the argument text: the tab, line end, vertical tab and form feed characters, and
/// the space. No other character counts, the no-break space included.
fn is_argument_blank(c: char) -> bool {
    matches!(c, '\t'..='\r' | ' ')
}

/// A letter in a name: an ASCII letter, or any character from U+0080 to U+00FF.
fn is_name_letter(c: char) -> bool {
    c.is_ascii_alphabetic() || ('\u{80}'..='\u{ff}').contains(&c)
}

/// A constant's name: a letter, then letters, digits and underscores. An underscore cannot
/// start it.
fn is_constant_name(name: &[char]) -> bool {
    match name.split_first() {
        Some((first, rest)) => {
            is_name_letter(*first) && rest.iter().all(|c| is_name_letter(*c) || c.is_ascii_digit() || *c == '_')
        }
        None => false,
    }
}

/// The form of a name in which two names that compare equal ignoring case are identical: the
/// letters fold to lower case, and the sharp s and the ligatures AE and TH compare equal to
/// the letter pairs they stand for.
fn name_comparison_key(name: &str) -> String {
    let mut key = String::new();
    for c in crate::frontend::scanner::fold_name(name).chars() {
        match c {
            '\u{df}' => key.push_str("ss"),
            '\u{e6}' => key.push_str("ae"),
            '\u{fe}' => key.push_str("th"),
            _ => key.push(c),
        }
    }
    key
}

/// Split the project's conditional-compilation arguments (`DEBUG = 1 : Level = -2`) into
/// `(folded name, value)` pairs.
///
/// Each argument is a name (see [`is_constant_name`]; a reserved word will do), an `=`, and a
/// 16-bit signed integer. Blanks are skipped before and after each part, and between a sign and
/// its digits. The value is an optional `+` or `-` and then digits; a sign alone is the value 0.
/// A run of digits is read as a 32-bit number, wrapping, and must then fit 16 bits. Without a
/// sign, five digits are the most a value may have, unless an earlier value (or this one) had a
/// sign, after which a run may be up to eleven digits long, signed or not. A name given twice
/// (ignoring case), an empty part, or any other text makes the whole text invalid; a text of
/// 1024 or more characters is refused before it is read.
pub fn parse_cond_comp_args(text: &str) -> Result<Vec<(String, CcValue)>, ConstantDeclarationsError> {
    if text.encode_utf16().count() > MAX_ARGUMENT_UNITS {
        return Err(ConstantDeclarationsError::DataTooLarge);
    }
    let mut scan = ArgumentScan { chars: text.chars().collect(), pos: 0, sign_seen: false };
    let mut out: Vec<(String, CcValue)> = Vec::new();
    scan.pos = scan.skip_blanks(0);
    if scan.at_end() {
        return Ok(out);
    }
    let entries = 1 + scan.chars[scan.pos..].iter().filter(|c| **c == ':').count();
    for entry in 1..=entries {
        let name = scan.read_name()?;
        let number = scan.read_value()?;
        let key = name_comparison_key(&name);
        if out.iter().any(|(n, _)| name_comparison_key(n) == key) {
            return Err(ConstantDeclarationsError::InvalidSyntax);
        }
        out.push((crate::frontend::scanner::fold_name(&name), CcValue::Integer(number)));
        scan.end_entry(entry == entries)?;
    }
    Ok(out)
}

/// A reading position in the project's conditional-compilation argument text.
struct ArgumentScan {
    chars: Vec<char>,
    pos: usize,
    /// Whether this or an earlier value had a sign, which lengthens the digit runs allowed.
    sign_seen: bool,
}

impl ArgumentScan {
    fn at(&self, i: usize) -> Option<char> {
        self.chars.get(i).copied()
    }

    fn at_end(&self) -> bool {
        self.pos == self.chars.len()
    }

    fn skip_blanks(&self, mut i: usize) -> usize {
        while self.at(i).is_some_and(is_argument_blank) {
            i += 1;
        }
        i
    }

    /// Reads a name and the `=` after it, and moves to the start of the value.
    fn read_name(&mut self) -> Result<String, ConstantDeclarationsError> {
        use ConstantDeclarationsError::InvalidSyntax;
        let pos = self.pos;
        // The name runs to the next `=` (which may lie beyond a `:`, and then is no name).
        let eq = (pos..self.chars.len()).find(|i| self.chars[*i] == '=').filter(|eq| *eq > pos).ok_or(InvalidSyntax)?;
        let mut name_end = eq;
        while name_end > pos && is_argument_blank(self.chars[name_end - 1]) {
            name_end -= 1;
        }
        let name = &self.chars[pos..name_end];
        if !is_constant_name(name) {
            return Err(InvalidSyntax);
        }
        let name: String = name.iter().collect();
        self.pos = self.skip_blanks(eq + 1);
        if self.at_end() {
            return Err(InvalidSyntax);
        }
        Ok(name)
    }

    /// Reads a signed or unsigned 16-bit value.
    fn read_value(&mut self) -> Result<i16, ConstantDeclarationsError> {
        use ConstantDeclarationsError::InvalidSyntax;
        let negative = self.at(self.pos) == Some('-');
        let signed = negative || self.at(self.pos) == Some('+');
        if signed {
            self.read_sign()?;
        }
        let digits_start = self.pos;
        while self.at(self.pos).is_some_and(|c| c.is_ascii_digit()) {
            self.pos += 1;
        }
        let digit_count = self.pos - digits_start;
        if digit_count == 0 && !signed {
            return Err(InvalidSyntax);
        }
        let longest_run = if self.sign_seen { 11 } else { 5 };
        if digit_count > longest_run {
            return Err(InvalidSyntax);
        }
        let magnitude = self.chars[digits_start..self.pos]
            .iter()
            .fold(0u32, |acc, c| acc.wrapping_mul(10).wrapping_add(c.to_digit(10).unwrap_or(0)));
        let number = if negative { (magnitude as i32).wrapping_neg() } else { magnitude as i32 };
        i16::try_from(number).map_err(|_| InvalidSyntax)
    }

    /// Passes the sign at the position and the blanks after it.
    fn read_sign(&mut self) -> Result<(), ConstantDeclarationsError> {
        self.sign_seen = true;
        let after_sign = self.skip_blanks(self.pos + 1);
        // A sign alone is a value; blanks after it must lead to something.
        if after_sign > self.pos + 1 && after_sign == self.chars.len() {
            return Err(ConstantDeclarationsError::InvalidSyntax);
        }
        self.pos = after_sign;
        Ok(())
    }

    /// Passes what follows a value: the end of the text after the last one, otherwise a `:` and
    /// the blanks after it, which must lead to another entry.
    fn end_entry(&mut self, last: bool) -> Result<(), ConstantDeclarationsError> {
        self.pos = self.skip_blanks(self.pos);
        if last {
            return if self.at_end() { Ok(()) } else { Err(ConstantDeclarationsError::InvalidSyntax) };
        }
        if self.at(self.pos) != Some(':') {
            return Err(ConstantDeclarationsError::InvalidSyntax);
        }
        self.pos = self.skip_blanks(self.pos + 1);
        if self.at_end() {
            return Err(ConstantDeclarationsError::InvalidSyntax);
        }
        Ok(())
    }
}
