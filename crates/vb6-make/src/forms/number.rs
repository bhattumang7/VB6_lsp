//! A number with a fraction or an exponent as a property block holds it: the type it
//! is stored as, and what a reader that asks for another type gets.

use super::coerce::{self, Source};

/// The ten-thousandths of a currency value in one.
const CURRENCY_UNIT: i64 = 10_000;
/// The most significant digits a number here may have, and the most decimal places.
const MOST_DIGITS: i64 = 28;

/// The stored type of a number that is not a whole number as written.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum Number {
    /// A whole value of up to seven digits.
    Single(f32),
    /// A whole value of up to fifteen digits.
    Double(f64),
    /// Up to four decimal places, in ten-thousandths.
    Currency(i64),
    /// Anything longer: `mantissa` / 10^`scale`.
    Decimal {
        negative: bool,
        mantissa: u128,
        scale: u8,
    },
}

impl Number {
    /// The type of the value with the digits `whole`.`fraction` times ten to the
    /// `exponent`.
    /// `None` for a number that no type takes.
    pub(super) fn new(
        negative: bool,
        whole: &str,
        fraction: &str,
        exponent: i64,
    ) -> Option<Number> {
        let all = [whole, fraction].concat();
        let mut digits = all.trim_start_matches('0');
        let mut power = exponent.saturating_sub(fraction.len() as i64);
        if digits.is_empty() {
            digits = "0";
        } else {
            let significant = digits.trim_end_matches('0');
            power = power.saturating_add((digits.len() - significant.len()) as i64);
            digits = significant;
        }
        let count = digits.len() as i64;
        let scale = power.saturating_neg().max(0);
        let whole_digits = count.saturating_add(power);
        if count > MOST_DIGITS || scale > MOST_DIGITS || whole_digits > MOST_DIGITS {
            // Past what is typed here, the system says which type takes it.
            return coerce::number(negative, digits, power);
        }
        // Both are at most 28 from here, so the mantissa fits.
        let mantissa = digits.parse::<u128>().expect("decimal digits")
            * 10u128.pow(power.max(0) as u32);
        let signed = |n: u128| if negative { -(n as f64) } else { n as f64 };
        Some(if scale == 0 && whole_digits <= 7 {
            Number::Single(signed(mantissa) as f32)
        } else if scale == 0 && whole_digits <= 15 {
            Number::Double(signed(mantissa))
        } else if (1..=4).contains(&scale) && whole_digits <= 15 {
            let units = mantissa * 10u128.pow(4 - scale as u32);
            let Ok(units) = i64::try_from(units) else {
                return coerce::number(negative, digits, power);
            };
            Number::Currency(if negative { -units } else { units })
        } else {
            Number::Decimal {
                negative,
                mantissa,
                scale: scale as u8,
            }
        })
    }

    /// The nearest whole number, halves to the even one.
    pub(super) fn whole(self) -> Option<i128> {
        Some(match self {
            Number::Single(n) => f64::from(n).round_ties_even() as i128,
            Number::Double(n) => n.round_ties_even() as i128,
            Number::Currency(units) => {
                divide_to_even(units.unsigned_abs().into(), CURRENCY_UNIT as u128) as i128
                    * i128::from(units.signum())
            }
            Number::Decimal {
                negative,
                mantissa,
                scale: 0,
            } => sign(negative, mantissa),
            // A decimal with places goes through a double.
            Number::Decimal {
                negative,
                mantissa,
                scale,
            } => {
                let high = (mantissa >> 64) as u32;
                let low = mantissa as u64;
                let power: f64 = format!("1e{scale}").parse().expect("a power of ten");
                let value = (f64::from(high) * 18_446_744_073_709_551_616.0 + low as f64) / power;
                let value = if negative { -value } else { value };
                value.round_ties_even() as i128
            }
        })
    }

    /// The value as a currency value, in ten-thousandths; `None` if it is out of the
    /// range of one.
    pub(super) fn currency(self) -> Option<i64> {
        let units = match self {
            Number::Single(n) => (f64::from(n) as i128).checked_mul(CURRENCY_UNIT.into())?,
            Number::Double(n) => (n as i128).checked_mul(CURRENCY_UNIT.into())?,
            Number::Currency(units) => units.into(),
            Number::Decimal {
                negative,
                mantissa,
                scale,
            } => {
                let units = if scale <= 4 {
                    mantissa.checked_mul(10u128.pow(4 - u32::from(scale)))?
                } else {
                    divide_to_even(mantissa, 10u128.pow(u32::from(scale) - 4))
                };
                sign(negative, units)
            }
        };
        i64::try_from(units).ok()
    }

    pub(super) fn is_zero(self) -> bool {
        match self {
            Number::Single(n) => n == 0.0,
            Number::Double(n) => n == 0.0,
            Number::Currency(units) => units == 0,
            Number::Decimal { mantissa, .. } => mantissa == 0,
        }
    }

    /// The value as a string, with `point` as the decimal symbol.
    pub(super) fn text(self, point: char) -> String {
        let (negative, mantissa, scale) = match self {
            Number::Single(n) => (n.is_sign_negative(), f64::from(n.abs()) as u128, 0),
            Number::Double(n) => (n.is_sign_negative(), n.abs() as u128, 0),
            Number::Currency(units) => (units < 0, units.unsigned_abs().into(), 4),
            Number::Decimal {
                negative,
                mantissa,
                scale,
            } => (negative, mantissa, scale),
        };
        if negative && mantissa == 0 {
            return self.system_text();
        }
        let unit = 10u128.pow(u32::from(scale));
        let fraction = format!("{:0width$}", mantissa % unit, width = usize::from(scale));
        let fraction = fraction.trim_end_matches('0');
        let sign = if negative { "-" } else { "" };
        match (mantissa / unit, scale) {
            (whole, 0) => format!("{sign}{whole}"),
            // Whether a zero leads is the user's setting.
            (0, _) => self.system_text(),
            (whole, _) if fraction.is_empty() => format!("{sign}{whole}"),
            (whole, _) => format!("{sign}{whole}{point}{fraction}"),
        }
    }
}

impl Number {
    /// The value as the system writes it in the user's locale.
    fn system_text(self) -> String {
        let units = coerce::string(&Source::Real(self)).expect("a number can be written");
        String::from_utf16_lossy(&units)
    }
}

fn sign(negative: bool, magnitude: u128) -> i128 {
    // At most 96 bits reach here.
    let magnitude = magnitude as i128;
    if negative {
        -magnitude
    } else {
        magnitude
    }
}

fn divide_to_even(value: u128, divisor: u128) -> u128 {
    let (quotient, rest) = (value / divisor, value % divisor);
    let up = rest * 2 > divisor || (rest * 2 == divisor && quotient % 2 == 1);
    quotient + u128::from(up)
}
