//! What an object gets when it asks a property block for a member as another type
//! than the line holds: the system's own conversion between variant types, in the
//! user's locale.

use super::number::Number;

/// What a line holds.
pub(super) enum Source<'a> {
    Text(&'a str),
    Whole(i32),
    Real(Number),
}

const INTEGER: u16 = 2;
const LONG: u16 = 3;
const SINGLE: u16 = 4;
const DOUBLE: u16 = 5;
const CURRENCY: u16 = 6;
const STRING: u16 = 8;
const BOOLEAN: u16 = 11;
const DECIMAL: u16 = 14;

/// The nonzero value as a Boolean; `None` when it does not convert.
pub(super) fn boolean(source: &Source<'_>) -> Option<bool> {
    system::convert(source, BOOLEAN, |v| v.low() as u16 != 0)
}

pub(super) fn integer(source: &Source<'_>) -> Option<i16> {
    system::convert(source, INTEGER, |v| v.low() as i16)
}

pub(super) fn long(source: &Source<'_>) -> Option<i32> {
    system::convert(source, LONG, |v| v.low() as i32)
}

/// Ten-thousandths.
pub(super) fn currency(source: &Source<'_>) -> Option<i64> {
    system::convert(source, CURRENCY, |v| v.low() as i64)
}

pub(super) fn string(source: &Source<'_>) -> Option<Vec<u16>> {
    system::convert(source, STRING, system::Variant::text)
}

/// The number with these digits times ten to the `power`, as the type the system
/// finds for it among single, double, currency and decimal; `None` if none takes it.
pub(super) fn number(negative: bool, digits: &str, power: i64) -> Option<Number> {
    let sign = if negative { "-" } else { "" };
    system::parse(&format!("{sign}{digits}e{power}"))
}

#[cfg(windows)]
mod system {
    use super::{Number, Source, CURRENCY, DECIMAL, DOUBLE, LONG, SINGLE, STRING};

    /// Type, three reserved words, then the value.
    #[repr(C)]
    pub(super) struct Variant {
        kind: u16,
        reserved: [u16; 3],
        data: [u64; 2],
    }

    impl Variant {
        const EMPTY: Variant = Variant {
            kind: 0,
            reserved: [0; 3],
            data: [0; 2],
        };

        pub(super) fn low(&self) -> u64 {
            self.data[0]
        }

        /// The characters of a string value.
        pub(super) fn text(&self) -> Vec<u16> {
            let string = self.data[0] as usize as *const u16;
            if string.is_null() {
                return Vec::new();
            }
            // SAFETY: a string value holds a string of that many characters.
            unsafe { std::slice::from_raw_parts(string, SysStringLen(string) as usize).to_vec() }
        }
    }

    #[link(name = "oleaut32")]
    extern "system" {
        fn VariantChangeType(to: *mut Variant, from: *const Variant, flags: u16, kind: u16) -> i32;
        fn VariantClear(value: *mut Variant) -> i32;
        fn SysAllocStringLen(text: *const u16, length: u32) -> *const u16;
        fn SysStringLen(text: *const u16) -> u32;
        fn VarParseNumFromStr(
            text: *const u16,
            locale: u32,
            flags: u32,
            parsed: *mut Parsed,
            digits: *mut u8,
        ) -> i32;
        fn VarNumFromParseNum(
            parsed: *const Parsed,
            digits: *const u8,
            types: u32,
            out: *mut Variant,
        ) -> i32;
    }

    fn variant(source: &Source<'_>) -> Variant {
        let mut out = Variant::EMPTY;
        let (kind, data) = match *source {
            Source::Text(text) => {
                let units: Vec<u16> = text.encode_utf16().collect();
                // SAFETY: the pointer and length are those of `units`.
                let string = unsafe { SysAllocStringLen(units.as_ptr(), units.len() as u32) };
                assert!(!string.is_null(), "out of memory");
                (STRING, string as usize as u64)
            }
            Source::Whole(n) => (LONG, u64::from(n as u32)),
            Source::Real(Number::Single(n)) => (SINGLE, u64::from(n.to_bits())),
            Source::Real(Number::Double(n)) => (DOUBLE, n.to_bits()),
            Source::Real(Number::Currency(n)) => (CURRENCY, n as u64),
            Source::Real(Number::Decimal {
                negative,
                mantissa,
                scale,
            }) => {
                // A decimal fills the whole value: scale, sign, high part, low part.
                out.reserved[0] = u16::from(scale) | if negative { 0x8000 } else { 0 };
                out.reserved[1] = (mantissa >> 64) as u16;
                out.reserved[2] = (mantissa >> 80) as u16;
                (DECIMAL, mantissa as u64)
            }
        };
        out.kind = kind;
        out.data[0] = data;
        out
    }

    /// How a number was read from its text.
    #[repr(C)]
    struct Parsed {
        digits: i32,
        flags_in: u32,
        flags_out: u32,
        used: i32,
        base_shift: i32,
        power: i32,
    }

    const MOST_PARSED_DIGITS: usize = 32;
    /// A minus sign, a decimal point and an exponent may be there.
    const NUMBER_FORM: u32 = 0x1910;
    /// The bit of each variant type that may hold the result.
    const TYPES: u32 = 1 << SINGLE | 1 << DOUBLE | 1 << CURRENCY | 1 << DECIMAL;
    const USER_LOCALE: u32 = 0x400;

    pub(super) fn parse(text: &str) -> Option<Number> {
        let units: Vec<u16> = text.encode_utf16().chain([0]).collect();
        let mut digits = [0u8; MOST_PARSED_DIGITS];
        let mut parsed = Parsed {
            digits: MOST_PARSED_DIGITS as i32,
            flags_in: NUMBER_FORM,
            flags_out: 0,
            used: 0,
            base_shift: 0,
            power: 0,
        };
        let mut out = Variant::EMPTY;
        // SAFETY: the text ends in a NUL, and the buffer holds as many digits as
        // the structure says.
        let typed = unsafe {
            VarParseNumFromStr(units.as_ptr(), USER_LOCALE, 0, &mut parsed, digits.as_mut_ptr())
                >= 0
                && VarNumFromParseNum(&parsed, digits.as_ptr(), TYPES, &mut out) >= 0
        };
        if !typed {
            return None;
        }
        Some(match out.kind {
            SINGLE => Number::Single(f32::from_bits(out.data[0] as u32)),
            DOUBLE => Number::Double(f64::from_bits(out.data[0])),
            CURRENCY => Number::Currency(out.data[0] as i64),
            _ => Number::Decimal {
                negative: out.reserved[0] & 0x8000 != 0,
                mantissa: u128::from(out.data[0])
                    | u128::from(out.reserved[1]) << 64
                    | u128::from(out.reserved[2]) << 80,
                scale: out.reserved[0] as u8,
            },
        })
    }

    pub(super) fn convert<T>(
        source: &Source<'_>,
        kind: u16,
        read: impl FnOnce(&Variant) -> T,
    ) -> Option<T> {
        // A line's small whole numbers are 16-bit values.
        let mut from = variant(source);
        if let Source::Whole(n) = *source {
            if i16::try_from(n).is_ok() {
                from.kind = super::INTEGER;
            }
        }
        let mut to = Variant::EMPTY;
        // SAFETY: both are initialised variants, cleared below.
        unsafe {
            let converted = VariantChangeType(&mut to, &from, 0, kind) >= 0;
            let out = converted.then(|| read(&to));
            VariantClear(&mut to);
            VariantClear(&mut from);
            out
        }
    }
}

#[cfg(not(windows))]
mod system {
    use super::{Number, Source};

    pub(super) fn parse(_text: &str) -> Option<Number> {
        unimplemented!("type a very long number without the system's parser")
    }

    pub(super) struct Variant;

    impl Variant {
        pub(super) fn low(&self) -> u64 {
            0
        }

        pub(super) fn text(&self) -> Vec<u16> {
            Vec::new()
        }
    }

    pub(super) fn convert<T>(
        _source: &Source<'_>,
        _kind: u16,
        _read: impl FnOnce(&Variant) -> T,
    ) -> Option<T> {
        unimplemented!("convert a property block member without the system's conversions")
    }
}
