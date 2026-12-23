//! Floating-point numbers of 80 bits: the numbers a sum, a product or a quotient is worked out
//! in while an expression is evaluated.
//!
//! A number has 64 significant bits and an exponent far beyond that of a Double, so
//! `1E308 * 10 / 10` is `1E308`. A result is rounded to the nearest number, halves to the even
//! one. Errors are not raised where they happen: they are noted in a [`FloatStatus`], and
//! whoever stores, converts or compares a number asks for them.

use std::cmp::Ordering;

/// The significant bits of a number.
const PRECISION: i32 = 64;
/// The significant bits of a Double and of a Single.
pub const DOUBLE_BITS: i32 = 53;
pub const SINGLE_BITS: i32 = 24;

/// The power of two of the lowest bit of the smallest number, and of the highest bit of the
/// largest, for each format.
const EXTENDED_RANGE: Range = Range { lowest: -16_445, highest: 16_383 };
const DOUBLE_RANGE: Range = Range { lowest: -1_074, highest: 1_023 };
const SINGLE_RANGE: Range = Range { lowest: -149, highest: 127 };

struct Range {
    lowest: i32,
    highest: i32,
}

/// What went wrong in the arithmetic done so far.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct FloatStatus {
    /// A number other than zero was divided by zero.
    pub divided_by_zero: bool,
    /// A result was too large for its format, or was no number at all (`0 / 0`).
    pub overflowed: bool,
}

/// A number of 64 significant bits.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Extended {
    negative: bool,
    magnitude: Magnitude,
}

#[derive(Clone, Copy, Debug, PartialEq)]
enum Magnitude {
    Zero,
    /// `mantissa * 2 ^ scale`, the highest bit of the mantissa set.
    Finite { mantissa: u64, scale: i32 },
    Infinite,
    NotANumber,
}

impl Extended {
    const NOT_A_NUMBER: Extended = Extended { negative: true, magnitude: Magnitude::NotANumber };

    const fn zero(negative: bool) -> Extended {
        Extended { negative, magnitude: Magnitude::Zero }
    }

    const fn infinite(negative: bool) -> Extended {
        Extended { negative, magnitude: Magnitude::Infinite }
    }

    /// `mantissa * 2 ^ scale`, exactly.
    fn exact(negative: bool, mantissa: u64, scale: i32) -> Extended {
        if mantissa == 0 {
            return Extended::zero(negative);
        }
        let shift = mantissa.leading_zeros();
        Extended { negative, magnitude: Magnitude::Finite { mantissa: mantissa << shift, scale: scale - shift as i32 } }
    }

    pub fn from_i64(value: i64) -> Extended {
        Extended::exact(value < 0, value.unsigned_abs(), 0)
    }

    pub fn from_f64(value: f64) -> Extended {
        let bits = value.to_bits();
        let negative = bits >> 63 != 0;
        let fraction = bits & ((1 << 52) - 1);
        match (bits >> 52 & 0x7FF) as i32 {
            0 => Extended::exact(negative, fraction, -1_074),
            0x7FF if fraction == 0 => Extended::infinite(negative),
            0x7FF => Extended::NOT_A_NUMBER,
            exponent => Extended::exact(negative, fraction | 1 << 52, exponent - 1_075),
        }
    }

    /// The value of a Currency, given in ten-thousandths.
    pub fn from_currency(units: i64) -> Extended {
        // A quotient by ten thousand neither overflows nor divides by zero.
        Extended::from_i64(units).divide(Extended::from_i64(10_000), &mut FloatStatus::default())
    }

    /// `significand * 2 ^ scale`, a little more when `inexact`, rounded to `bits` bits.
    fn rounded(negative: bool, value: Unrounded, bits: i32, range: &Range, status: &mut FloatStatus) -> Extended {
        match value.round(bits, range.lowest) {
            None => Extended::zero(negative),
            Some((mantissa, scale)) => {
                let result = Extended::exact(negative, mantissa, scale);
                if result.top_exponent() > range.highest {
                    status.overflowed = true;
                    return Extended::infinite(negative);
                }
                result
            }
        }
    }

    /// The power of two of the highest bit.
    fn top_exponent(self) -> i32 {
        match self.magnitude {
            Magnitude::Finite { scale, .. } => scale + PRECISION - 1,
            _ => i32::MIN,
        }
    }

    pub fn is_zero(self) -> bool {
        self.magnitude == Magnitude::Zero
    }

    pub fn is_negative(self) -> bool {
        self.negative && !self.is_zero()
    }

    pub fn negate(self) -> Extended {
        Extended { negative: !self.negative, ..self }
    }

    pub fn abs(self) -> Extended {
        Extended { negative: false, ..self }
    }

    pub fn add(self, other: Extended, status: &mut FloatStatus) -> Extended {
        use Magnitude::{Finite, Infinite, NotANumber, Zero};
        match (self.magnitude, other.magnitude) {
            (NotANumber, _) | (_, NotANumber) => Extended::NOT_A_NUMBER,
            (Infinite, Infinite) if self.negative != other.negative => {
                status.overflowed = true;
                Extended::NOT_A_NUMBER
            }
            (Infinite, _) => self,
            (_, Infinite) => other,
            (Zero, Zero) => Extended::zero(self.negative && other.negative),
            (_, Zero) => self,
            (Zero, _) => other,
            (Finite { mantissa: a, scale: a_scale }, Finite { mantissa: b, scale: b_scale }) => {
                if (a_scale, a) >= (b_scale, b) {
                    self.add_smaller(a, a_scale, other.negative, b, b_scale, status)
                } else {
                    other.add_smaller(b, b_scale, self.negative, a, a_scale, status)
                }
            }
        }
    }

    /// Adds a number whose magnitude is not above that of `self`, which is `a * 2 ^ a_scale`.
    fn add_smaller(self, a: u64, a_scale: i32, b_negative: bool, b: u64, b_scale: i32, status: &mut FloatStatus) -> Extended {
        // 63 bits below the lowest one of the larger number keep the rounding exact.
        const GUARD: i32 = 63;
        let larger = u128::from(a) << GUARD;
        let smaller = u128::from(b) << GUARD;
        let distance = (a_scale - b_scale) as u32;
        let (aligned, lost) = match distance {
            0..=127 => (smaller >> distance, smaller & ((1 << distance) - 1) != 0),
            _ => (0, true),
        };
        let significand = if self.negative == b_negative { larger + aligned } else { larger - aligned - u128::from(lost) };
        if significand == 0 && !lost {
            return Extended::zero(false);
        }
        let value = Unrounded { significand, scale: a_scale - GUARD, inexact: lost };
        Extended::rounded(self.negative, value, PRECISION, &EXTENDED_RANGE, status)
    }

    pub fn subtract(self, other: Extended, status: &mut FloatStatus) -> Extended {
        self.add(other.negate(), status)
    }

    pub fn multiply(self, other: Extended, status: &mut FloatStatus) -> Extended {
        use Magnitude::{Finite, Infinite, NotANumber, Zero};
        let negative = self.negative != other.negative;
        match (self.magnitude, other.magnitude) {
            (NotANumber, _) | (_, NotANumber) => Extended::NOT_A_NUMBER,
            (Infinite, Zero) | (Zero, Infinite) => {
                status.overflowed = true;
                Extended::NOT_A_NUMBER
            }
            (Infinite, _) | (_, Infinite) => Extended::infinite(negative),
            (Zero, _) | (_, Zero) => Extended::zero(negative),
            (Finite { mantissa: a, scale: a_scale }, Finite { mantissa: b, scale: b_scale }) => {
                let significand = u128::from(a) * u128::from(b);
                let value = Unrounded { significand, scale: a_scale + b_scale, inexact: false };
                Extended::rounded(negative, value, PRECISION, &EXTENDED_RANGE, status)
            }
        }
    }

    pub fn divide(self, other: Extended, status: &mut FloatStatus) -> Extended {
        use Magnitude::{Finite, Infinite, NotANumber, Zero};
        let negative = self.negative != other.negative;
        match (self.magnitude, other.magnitude) {
            (NotANumber, _) | (_, NotANumber) => Extended::NOT_A_NUMBER,
            (Infinite, Infinite) | (Zero, Zero) => {
                status.overflowed = true;
                Extended::NOT_A_NUMBER
            }
            (Infinite, _) => Extended::infinite(negative),
            (Zero, _) | (_, Infinite) => Extended::zero(negative),
            (_, Zero) => {
                status.divided_by_zero = true;
                Extended::infinite(negative)
            }
            (Finite { mantissa: a, scale: a_scale }, Finite { mantissa: b, scale: b_scale }) => {
                // Two steps of long division give 64 bits or more and what is left over.
                let (first, rest) = (u128::from(a) / u128::from(b), u128::from(a) % u128::from(b));
                let next = rest << 64;
                let (low, rest) = (next / u128::from(b), next % u128::from(b));
                let value = Unrounded { significand: first << 64 | low, scale: a_scale - b_scale - 64, inexact: rest != 0 };
                Extended::rounded(negative, value, PRECISION, &EXTENDED_RANGE, status)
            }
        }
    }

    /// How two numbers compare, or `None` when one of them is no number.
    pub fn compare(self, other: Extended) -> Option<Ordering> {
        let rank = |v: Extended| -> Option<i8> {
            let size = match v.magnitude {
                Magnitude::Zero => 0,
                Magnitude::Finite { .. } => 1,
                Magnitude::Infinite => 2,
                Magnitude::NotANumber => return None,
            };
            Some(if v.negative { -size } else { size })
        };
        let by_rank = rank(self)?.cmp(&rank(other)?);
        if by_rank != Ordering::Equal {
            return Some(by_rank);
        }
        Some(match (self.magnitude, other.magnitude) {
            (Magnitude::Finite { mantissa: a, scale: a_scale }, Magnitude::Finite { mantissa: b, scale: b_scale }) => {
                let size = (a_scale, a).cmp(&(b_scale, b));
                if self.negative { size.reverse() } else { size }
            }
            _ => Ordering::Equal,
        })
    }

    /// The number rounded to `bits` significant bits, its exponent as free as before.
    pub fn round_to(self, bits: i32) -> Extended {
        match self.magnitude {
            Magnitude::Finite { mantissa, scale } => {
                // Rounding up from the largest number is the only way to leave the range.
                let value = Unrounded { significand: u128::from(mantissa), scale, inexact: false };
                Extended::rounded(self.negative, value, bits, &EXTENDED_RANGE, &mut FloatStatus::default())
            }
            _ => self,
        }
    }

    /// The number stored as a Double.
    pub fn to_f64(self, status: &mut FloatStatus) -> f64 {
        self.store(DOUBLE_BITS, &DOUBLE_RANGE, status)
    }

    /// The number stored as a Single.
    pub fn to_f32(self, status: &mut FloatStatus) -> f32 {
        self.store(SINGLE_BITS, &SINGLE_RANGE, status) as f32
    }

    fn store(self, bits: i32, range: &Range, status: &mut FloatStatus) -> f64 {
        let stored = match self.magnitude {
            Magnitude::Finite { mantissa, scale } => {
                let value = Unrounded { significand: u128::from(mantissa), scale, inexact: false };
                Extended::rounded(self.negative, value, bits, range, status)
            }
            _ => self,
        };
        stored.as_double()
    }

    /// The number as a Double that holds all of its bits.
    fn as_double(self) -> f64 {
        let size = match self.magnitude {
            Magnitude::Zero => 0.0,
            Magnitude::Finite { mantissa, scale } => {
                let low = mantissa.trailing_zeros();
                (mantissa >> low) as f64 * power_of_two(scale + low as i32)
            }
            Magnitude::Infinite => f64::INFINITY,
            Magnitude::NotANumber => f64::NAN,
        };
        if self.negative { -size } else { size }
    }

    /// The nearest whole number, halves to the even one; `None` when it has more than 64 bits.
    pub fn to_i64(self) -> Option<i64> {
        match self.magnitude {
            Magnitude::Zero => Some(0),
            Magnitude::Finite { mantissa, scale } => {
                let whole = match scale {
                    // The highest bit is set, so the number has more than 64 bits.
                    1.. => return None,
                    0 => i128::from(mantissa),
                    _ => {
                        let value = Unrounded { significand: u128::from(mantissa), scale, inexact: false };
                        value.shifted(scale.unsigned_abs()) as i128
                    }
                };
                i64::try_from(if self.negative { -whole } else { whole }).ok()
            }
            Magnitude::Infinite | Magnitude::NotANumber => None,
        }
    }

    /// The whole part: the number rounded towards zero.
    pub fn truncate(self) -> Extended {
        match self.magnitude {
            Magnitude::Finite { mantissa, scale } if scale < 0 => {
                let whole = mantissa.checked_shr(scale.unsigned_abs()).unwrap_or(0);
                Extended::exact(self.negative, whole, 0)
            }
            _ => self,
        }
    }

    /// The largest whole number that is not above the number.
    pub fn floor(self) -> Extended {
        let whole = self.truncate();
        if self.negative && whole != self {
            // The whole part has fewer than 64 bits, so taking one off it is exact.
            return whole.subtract(Extended::from_i64(1), &mut FloatStatus::default());
        }
        whole
    }
}

fn power_of_two(exponent: i32) -> f64 {
    if exponent < -1_022 {
        f64::from_bits(1 << (exponent + 1_074))
    } else {
        f64::from_bits(((exponent + 1_023) as u64) << 52)
    }
}

/// `significand * 2 ^ scale`, and a little more when `inexact`.
#[derive(Clone, Copy)]
struct Unrounded {
    significand: u128,
    scale: i32,
    inexact: bool,
}

impl Unrounded {
    /// Rounded to `bits` bits (64 at most), none of them below `2 ^ lowest`: the mantissa and
    /// its scale, or `None` for zero.
    fn round(self, bits: i32, lowest: i32) -> Option<(u64, i32)> {
        let length = 128 - self.significand.leading_zeros() as i32;
        let drop = (length - bits).max(lowest - self.scale).max(0);
        let kept = self.shifted(drop as u32);
        if kept == 0 {
            return None;
        }
        // Rounding up may have carried into one bit more, and leaves only zeros below it.
        if kept >> bits != 0 {
            return Some(((kept >> 1) as u64, self.scale + drop + 1));
        }
        Some((kept as u64, self.scale + drop))
    }

    /// The significand without its lowest `drop` bits, rounded to the nearest, halves to even.
    fn shifted(self, drop: u32) -> u128 {
        if drop == 0 {
            return self.significand;
        }
        if drop > 128 {
            return 0;
        }
        let kept = self.significand.checked_shr(drop).unwrap_or(0);
        let half = 1u128 << (drop - 1);
        let rest = self.significand & (half | (half - 1));
        let up = rest > half || (rest == half && (self.inexact || kept & 1 != 0));
        kept + u128::from(up)
    }
}

/// `x ^ y` for an `x` other than zero, negative only when `y` is a whole number, before it is
/// stored. Beyond the largest Double the result is infinite, and it may be zero.
///
/// The power is worked out as `2 ^ (y * log2 |x|)`, the logarithm times `y` and the power of the
/// fraction each rounded to 64 bits.
pub fn power(x: f64, y: f64) -> f64 {
    let negative = x < 0.0 && is_odd(y);
    let size = power_of_magnitude(x.abs(), y);
    if negative { -size } else { size }
}

/// Whether a Double is a whole number that two does not divide.
fn is_odd(value: f64) -> bool {
    // Every Double from 2 ^ 53 up is even.
    value.abs() < 9_007_199_254_740_992.0 && value.trunc() == value && value as i64 & 1 != 0
}

fn power_of_magnitude(x: f64, y: f64) -> f64 {
    let exponent = times_log2(x, y);
    // Far beyond what a Double holds in either direction.
    let bound = Extended::from_i64(2_000);
    if exponent.abs().compare(bound) != Some(Ordering::Less) {
        return if exponent.negative { 0.0 } else { f64::INFINITY };
    }
    let whole = exponent.to_i64().unwrap_or(0);
    let mut exact = FloatStatus::default();
    let fraction = exponent.subtract(Extended::from_i64(whole), &mut exact);
    let power = two_to_the_power_less_one(fraction).add(Extended::from_i64(1), &mut exact);
    let Magnitude::Finite { mantissa, scale } = power.magnitude else { return 0.0 };
    let result = Extended::exact(false, mantissa, scale + whole as i32).round_to(DOUBLE_BITS);
    if result.top_exponent() < -1_022 {
        return below_the_normal_doubles(result);
    }
    result.to_f64(&mut exact)
}

/// A result of 53 bits below `2 ^ -1022`, cut off after the last bit a Double has there.
fn below_the_normal_doubles(value: Extended) -> f64 {
    let Magnitude::Finite { mantissa, scale } = value.magnitude else { return 0.0 };
    let drop = (DOUBLE_RANGE.lowest - scale).unsigned_abs();
    f64::from_bits(mantissa.checked_shr(drop).unwrap_or(0))
}

/// The upper half of the product of two numbers of 128 bits.
fn high_product(a: u128, b: u128) -> u128 {
    const LOW: u128 = (1 << 64) - 1;
    let (a_high, a_low) = (a >> 64, a & LOW);
    let (b_high, b_low) = (b >> 64, b & LOW);
    let middle = a_high * b_low + (a_low * b_low >> 64);
    let other = a_low * b_high + (middle & LOW);
    a_high * b_high + (middle >> 64) + (other >> 64)
}

/// `y * log2(x)` for an `x` above zero.
fn times_log2(x: f64, y: f64) -> Extended {
    let Magnitude::Finite { mantissa, scale } = Extended::from_f64(x).magnitude else { return Extended::zero(false) };
    let whole = scale + PRECISION - 1;
    // The fraction of the logarithm, bit by bit: squaring a number from 1 up to 2 doubles its
    // logarithm. The number has 127 bits after the point, and so has the fraction.
    let mut number = u128::from(mantissa) << 64;
    let mut fraction = 0u128;
    for _ in 0..127 {
        number = high_product(number, number);
        fraction <<= 1;
        if number >> 127 != 0 {
            fraction |= 1;
        } else {
            number <<= 1;
        }
    }
    // Next to 1 the logarithm keeps all of the bits of its fraction.
    let (negative, significand, log_scale) = match whole {
        0 => (false, fraction, -127),
        -1 => (true, (1 << 127) - fraction, -127),
        1.. => (false, ((whole as u128) << 116) + (fraction >> 11), -116),
        _ => (true, (u128::from(whole.unsigned_abs()) << 116) - (fraction >> 11), -116),
    };
    let Magnitude::Finite { mantissa: y_mantissa, scale: y_scale } = Extended::from_f64(y).magnitude else {
        return Extended::zero(false);
    };
    if significand == 0 {
        return Extended::zero(false);
    }
    let shift = significand.leading_zeros();
    let significand = significand << shift;
    let (high, low) = (significand >> 64, significand & ((1 << 64) - 1));
    let low = low * u128::from(y_mantissa);
    let value = Unrounded {
        significand: high * u128::from(y_mantissa) + (low >> 64),
        scale: log_scale - shift as i32 + 64 + y_scale,
        inexact: low & ((1 << 64) - 1) != 0,
    };
    // The product is far inside the range of the exponent.
    Extended::rounded(negative != (y < 0.0), value, PRECISION, &EXTENDED_RANGE, &mut FloatStatus::default())
}

/// The natural logarithm of 2, in 128 bits after the point.
const LN_2: u128 = 0xB172_17F7_D1CF_79AB_C9E3_B398_03F2_F6AF;

/// `2 ^ x - 1` for an `x` from -1/2 to 1/2.
fn two_to_the_power_less_one(x: Extended) -> Extended {
    let Magnitude::Finite { mantissa, scale } = x.magnitude else { return x };
    // The sum of z + z^2 / 2! + z^3 / 3! + ... for z = x * ln 2, the odd and the even terms
    // apart, all with 128 bits after the point.
    let z = high_product(u128::from(mantissa) << 64, LN_2).checked_shr((scale + 64).unsigned_abs()).unwrap_or(0);
    let (mut odd, mut even) = (0u128, 0u128);
    let mut term = z;
    let mut n = 1u128;
    while term != 0 {
        if n % 2 == 1 {
            odd += term;
        } else {
            even += term;
        }
        n += 1;
        term = high_product(term, z) / n;
    }
    let sum = if x.negative { odd - even } else { odd + even };
    let value = Unrounded { significand: sum, scale: -128, inexact: true };
    Extended::rounded(x.negative, value, PRECISION, &EXTENDED_RANGE, &mut FloatStatus::default())
}
