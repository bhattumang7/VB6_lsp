//! The value of a number written in decimal, with an optional point and exponent.
//!
//! VB6 keeps a limited count of significant digits and works out a Double in 64-bit extended
//! precision, multiplying by powers of ten that are themselves rounded. The result can differ in
//! its last bit from the Double nearest to the written number, and such constants are compiled as
//! VB6 has them.

/// Significant digits kept for a Double.
pub const DOUBLE_DIGITS: usize = 20;
/// Significant digits kept for a Currency.
const CURRENCY_DIGITS: usize = 21;
/// Digits that make a whole number a Double holds exactly, and all a Currency may have before
/// its point.
const EXACT_DIGITS: usize = 15;
/// An exponent that has reached this value and has a further digit is too large to be read.
pub const EXPONENT_LIMIT: i64 = 0x666_6666;
/// No power of ten beyond this one is used: the result is out of range long before.
const MAX_POWER: u64 = 511;

/// Why text has no value as a number.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NumberProblem {
    /// It is not written as a number.
    NotANumber,
    /// The number, or its exponent alone, is too large.
    TooLarge,
}

/// A number as `digits * 10^power`.
struct Decimal {
    /// At least one digit. The first is zero only for the number zero.
    digits: Vec<u8>,
    power: i64,
    /// A digit other than zero did not fit and was left out.
    inexact: bool,
}

/// Reads digits with at most one point, then an optional `e`, sign and digits. `keep` is the most
/// significant digits kept.
fn read(text: &str, keep: usize) -> Result<Decimal, NumberProblem> {
    let (mantissa, exponent) = match text.split_once('e') {
        Some((mantissa, exponent)) => (mantissa, Some(exponent)),
        None => (text, None),
    };
    let mut number = Decimal { digits: Vec::new(), power: 0, inexact: false };
    let (mut any_digit, mut after_point) = (false, false);
    for c in mantissa.chars() {
        if c == '.' && !after_point {
            after_point = true;
            continue;
        }
        let digit = c.to_digit(10).ok_or(NumberProblem::NotANumber)? as u8;
        any_digit = true;
        let leading_zero = digit == 0 && number.digits.is_empty();
        if leading_zero || number.digits.len() < keep {
            if !leading_zero {
                number.digits.push(digit);
            }
            number.power -= i64::from(after_point);
        } else {
            number.inexact |= digit != 0;
            number.power += i64::from(!after_point);
        }
    }
    if !any_digit {
        return Err(NumberProblem::NotANumber);
    }
    while number.digits.len() > 1 && number.digits.last() == Some(&0) {
        number.digits.pop();
        number.power += 1;
    }
    if number.digits.is_empty() {
        number.digits.push(0);
    }
    if let Some(exponent) = exponent {
        number.power += read_exponent(exponent)?;
    }
    Ok(number)
}

/// An exponent with its optional sign.
fn read_exponent(text: &str) -> Result<i64, NumberProblem> {
    let digits = text.strip_prefix(['+', '-']).unwrap_or(text);
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return Err(NumberProblem::NotANumber);
    }
    let mut value = 0i64;
    for b in digits.bytes() {
        if value >= EXPONENT_LIMIT {
            return Err(NumberProblem::TooLarge);
        }
        value = value * 10 + i64::from(b - b'0');
    }
    Ok(if text.starts_with('-') { -value } else { value })
}

/// The Double that `text` stands for.
pub fn double_value(text: &str) -> Result<f64, NumberProblem> {
    double_value_of_digits(text, DOUBLE_DIGITS)
}

/// The Double that the first `keep` significant digits of `text` stand for.
pub fn double_value_of_digits(text: &str, keep: usize) -> Result<f64, NumberProblem> {
    let number = read(text, keep)?;
    let mantissa = if number.digits.len() <= EXACT_DIGITS {
        number.digits.iter().fold(0u128, |value, &d| value * 10 + u128::from(d))
    } else {
        // Each step is rounded, which matters once the value passes 64 bits.
        number.digits.iter().fold(0u128, |value, &d| round_to_64_bits(round_to_64_bits(value * 10) + u128::from(d)))
    };
    if mantissa == 0 {
        return Ok(0.0);
    }
    Extended::from_integer(mantissa).times_power_of_ten(number.power).to_double().ok_or(NumberProblem::TooLarge)
}

/// The Currency that `text` stands for, in ten-thousandths. Halves round to the even unit.
/// `None` when `text` is no number or a Currency cannot hold it.
pub fn currency_units(text: &str) -> Option<i64> {
    i64::try_from(currency_magnitude(text).ok()?).ok()
}

/// [`currency_units`] before the check that a Currency holds it, for text whose sign was taken off.
pub fn currency_magnitude(text: &str) -> Result<i128, NumberProblem> {
    let number = read(text, CURRENCY_DIGITS)?;
    // This holds for zero too: `0E14@` has a value and `0E15@` has none.
    if number.digits.len() as i64 + number.power > EXACT_DIGITS as i64 {
        return Err(NumberProblem::TooLarge);
    }
    Ok(number.rounded(4))
}

/// The whole number that the first `keep` significant digits of `text` round to, halves to even.
/// More than `most` digits before the point are too many, for a zero as well.
pub fn whole_value(text: &str, keep: usize, most: i64) -> Result<i64, NumberProblem> {
    let number = read(text, keep)?;
    let whole_digits = number.digits.len() as i64 + number.power;
    if whole_digits > most {
        return Err(NumberProblem::TooLarge);
    }
    if number.digits == [0] {
        return Ok(0);
    }
    // No more digits than these fit whatever they are.
    if whole_digits > 18 {
        return Err(NumberProblem::TooLarge);
    }
    i64::try_from(number.rounded(0)).map_err(|_| NumberProblem::TooLarge)
}

impl Decimal {
    /// The number times `10^scale`, rounded to a whole number, halves to even. The result has at
    /// most 19 digits.
    fn rounded(&self, scale: i64) -> i128 {
        let digits = self.digits.iter().fold(0i128, |value, &d| value * 10 + i128::from(d));
        let shift = self.power + scale;
        if shift >= 0 {
            return if digits == 0 { 0 } else { digits * 10i128.pow(shift as u32) };
        }
        if shift < -(CURRENCY_DIGITS as i64) {
            // Less than a tenth.
            return 0;
        }
        let unit = 10i128.pow(-shift as u32);
        let (whole, twice_rest) = (digits / unit, digits % unit * 2);
        let up = twice_rest > unit || (twice_rest == unit && (self.inexact || whole % 2 == 1));
        whole + i128::from(up)
    }
}

/// `value` without its lowest `bits` bits, rounded to nearest and to even on a tie.
fn round_off(value: u128, bits: u32) -> u128 {
    if bits == 0 {
        return value;
    }
    let (kept, rest, half) = (value >> bits, value & ((1 << bits) - 1), 1 << (bits - 1));
    kept + u128::from(rest > half || (rest == half && kept & 1 == 1))
}

/// `value` rounded to 64 significant bits.
fn round_to_64_bits(value: u128) -> u128 {
    let excess = (128 - value.leading_zeros()).saturating_sub(64);
    round_off(value, excess) << excess
}

/// A positive number of 64-bit precision: `mantissa * 2^exponent`, the top bit of the mantissa set.
#[derive(Clone, Copy)]
struct Extended {
    mantissa: u64,
    exponent: i32,
}

impl Extended {
    /// `value`, which is not zero, rounded to 64 bits.
    fn from_integer(value: u128) -> Self {
        Self::normalized(value, 0)
    }

    fn normalized(value: u128, exponent: i32) -> Self {
        let length = 128 - value.leading_zeros();
        if length <= 64 {
            let shift = 64 - length;
            return Self { mantissa: (value << shift) as u64, exponent: exponent - shift as i32 };
        }
        let shift = length - 64;
        match u64::try_from(round_off(value, shift)) {
            Ok(mantissa) => Self { mantissa, exponent: exponent + shift as i32 },
            // Rounding carried into a 65th bit.
            Err(_) => Self { mantissa: 1 << 63, exponent: exponent + shift as i32 + 1 },
        }
    }

    fn times(self, other: Self) -> Self {
        Self::normalized(u128::from(self.mantissa) * u128::from(other.mantissa), self.exponent + other.exponent)
    }

    /// Multiplies by one tabulated power for each hexadecimal digit of `power`, the lowest first,
    /// rounding every time.
    fn times_power_of_ten(self, power: i64) -> Self {
        let table = if power < 0 { &NEGATIVE_POWERS } else { &POSITIVE_POWERS };
        let mut rest = power.unsigned_abs().min(MAX_POWER) as usize;
        let mut value = self;
        for powers in table.chunks(15) {
            if rest % 16 != 0 {
                let (mantissa, exponent) = powers[rest % 16 - 1];
                value = value.times(Self { mantissa, exponent });
            }
            rest /= 16;
        }
        value
    }

    /// The nearest Double, or `None` when it is beyond the largest one.
    fn to_double(self) -> Option<f64> {
        /// The exponent of the lowest bit a Double can have.
        const LOWEST_BIT: i32 = -1074;
        let bits_dropped = (LOWEST_BIT - self.exponent).max(11);
        if bits_dropped > 64 {
            return Some(0.0);
        }
        let mantissa = round_off(u128::from(self.mantissa), bits_dropped as u32) as u64;
        // The hidden bit of the mantissa, and a carry out of it, add to the exponent field.
        let field = (self.exponent + bits_dropped - LOWEST_BIT) as u64;
        if field >= 0x7fe {
            return None;
        }
        let value = f64::from_bits((field << 52) + mantissa);
        value.is_finite().then_some(value)
    }
}

/// 10^1 to 10^15, 10^16 to 10^240 in steps of 10^16, and 10^256.
const POSITIVE_POWERS: [(u64, i32); 31] = [
    (0xa000_0000_0000_0000, -60),
    (0xc800_0000_0000_0000, -57),
    (0xfa00_0000_0000_0000, -54),
    (0x9c40_0000_0000_0000, -50),
    (0xc350_0000_0000_0000, -47),
    (0xf424_0000_0000_0000, -44),
    (0x9896_8000_0000_0000, -40),
    (0xbebc_2000_0000_0000, -37),
    (0xee6b_2800_0000_0000, -34),
    (0x9502_f900_0000_0000, -30),
    (0xba43_b740_0000_0000, -27),
    (0xe8d4_a510_0000_0000, -24),
    (0x9184_e72a_0000_0000, -20),
    (0xb5e6_20f4_8000_0000, -17),
    (0xe35f_a931_a000_0000, -14),
    (0x8e1b_c9bf_0400_0000, -10),
    (0x9dc5_ada8_2b70_b59e, 43),
    (0xaf29_8d05_0e43_95d7, 96),
    (0xc278_1f49_ffcf_a6d5, 149),
    (0xd7e7_7a8f_87da_f7fc, 202),
    (0xefb3_ab16_c59b_14a3, 255),
    (0x850f_adc0_9923_329e, 309),
    (0x93ba_47c9_80e9_8ce0, 362),
    (0xa402_b9c5_a8d3_a6e7, 415),
    (0xb616_a12b_7fe6_17aa, 468),
    (0xca28_a291_859b_bf93, 521),
    (0xe070_f78d_3927_556b, 574),
    (0xf92e_0c35_3782_6146, 627),
    (0x8a52_96ff_e33c_c930, 681),
    (0x9991_a6f3_d6bf_1766, 734),
    (0xaa7e_ebfb_9df9_de8e, 787),
];

/// 10^-1 to 10^-15, 10^-16 to 10^-240 in steps of 10^-16, and 10^-256.
const NEGATIVE_POWERS: [(u64, i32); 31] = [
    (0xcccc_cccc_cccc_cccd, -67),
    (0xa3d7_0a3d_70a3_d70a, -70),
    (0x8312_6e97_8d4f_df3b, -73),
    (0xd1b7_1758_e219_652c, -77),
    (0xa7c5_ac47_1b47_8423, -80),
    (0x8637_bd05_af6c_69b6, -83),
    (0xd6bf_94d5_e57a_42bc, -87),
    (0xabcc_7711_8461_cefd, -90),
    (0x8970_5f41_36b4_a597, -93),
    (0xdbe6_fece_bded_d5bf, -97),
    (0xafeb_ff0b_cb24_aaff, -100),
    (0x8cbc_cc09_6f50_88cc, -103),
    (0xe12e_1342_4bb4_0e13, -107),
    (0xb424_dc35_095c_d80f, -110),
    (0x901d_7cf7_3ab0_acd9, -113),
    (0xe695_94be_c44d_e15b, -117),
    (0xcfb1_1ead_4539_94ba, -170),
    (0xbb12_7c53_b17e_c159, -223),
    (0xa87f_ea27_a539_e9a5, -276),
    (0x97c5_60ba_6b09_19a6, -329),
    (0x88b4_02f7_fd75_539b, -382),
    (0xf643_35bc_f065_d37d, -436),
    (0xddd0_467c_64bc_e4a1, -489),
    (0xc7ca_ba6e_7c53_82c9, -542),
    (0xb3f4_e093_db73_a093, -595),
    (0xa217_27db_38cb_0030, -648),
    (0x91ff_8377_5423_cc06, -701),
    (0x8380_dea9_3da4_bc60, -754),
    (0xece5_3cec_4a31_4ebe, -808),
    (0xd560_5fcd_cf32_e1d7, -861),
    (0xc031_4325_637a_193a, -914),
];
