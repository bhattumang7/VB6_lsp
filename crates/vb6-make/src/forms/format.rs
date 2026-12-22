//! The `DataFormat` object of a bound control: its `BeginProperty` block, and what the
//! object writes into the form data.

use vb6_formats::frm::{Property, PropValue};

use super::coerce::{self, Source};
use super::number::Number;
use super::value::{self, Files, Member, Value};
use super::{Environment, FormError};

const SIGNATURE: u32 = 0x6B26_3850;
const VERSION: u32 = 0x0006_0002;
/// The format type whose True, False and Null values are stored with it.
const BOOLEAN_FORMAT: i32 = 5;

/// What the object holds after it has read its block.
struct DataFormat {
    format_type: i32,
    format: Vec<u16>,
    has_values: i32,
    /// True, False and Null.
    values: [Stored; 3],
    /// Whether the block gave at least the first of them.
    has_read_values: bool,
    first_day: i32,
    first_week: i32,
    locale: u32,
    sub_format: i32,
}

/// One of the three values as the object keeps it.
#[derive(Clone)]
enum Stored {
    /// The Boolean or the empty string a new object has.
    Boolean(bool),
    Text(Vec<u16>),
    Number(StoredNumber),
}

#[derive(Clone, Copy)]
enum StoredNumber {
    Whole(i32),
    Real(Number),
}

/// The stored object for the members of a block on a control of class `class`, or
/// `None` if it is the format such a control has anyway.
pub(super) fn save(
    control: &str,
    class: &str,
    members: &[Property],
    companions: Files<'_>,
    environment: &Environment,
) -> Result<Option<Vec<u8>>, FormError> {
    let object = load(control, members, companions, environment)?;
    let default_type = match class {
        "PictureBox" | "Image" => 2,
        "CheckBox" => 4,
        _ => 0,
    };
    // The locale and the sub-format type do not count. A value that was read is a
    // string or a number, neither of which equals the Boolean a new object has.
    let is_default = object.format_type == default_type
        && object.format.is_empty()
        && !object.has_read_values
        && object.first_day == 0
        && object.first_week == 0;
    if is_default {
        return Ok(None);
    }
    write(&object).map(Some)
}

fn load(
    control: &str,
    members: &[Property],
    companions: Files<'_>,
    environment: &Environment,
) -> Result<DataFormat, FormError> {
    // Of two members with one name, the first is read.
    let member = |name: &str| {
        members
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(name) && matches!(p.value, PropValue::Scalar(_)))
            .and_then(|p| value::find_in(control, std::slice::from_ref(p), name, companions))
    };
    // A number the object cannot take counts as not given.
    let number = |name: &str| -> Result<Option<i32>, FormError> {
        Ok(match member(name) {
            Some(v) => long(&v)?,
            None => None,
        })
    };
    // A member held in the companion file is not a string: the format stays empty.
    let format = match member("Format") {
        Some(v) if !matches!(v.member()?, Member::Blob) => text(&v, environment.decimal_symbol)?,
        _ => Vec::new(),
    };
    let mut object = DataFormat {
        format_type: number("Type")?.unwrap_or(0),
        format,
        has_values: number("HaveTrueFalseNull")?.unwrap_or(0),
        values: [
            Stored::Boolean(true),
            Stored::Boolean(false),
            Stored::Text(Vec::new()),
        ],
        has_read_values: false,
        first_day: 0,
        first_week: 0,
        locale: environment.thread_locale,
        sub_format: 0,
    };
    if object.has_values != 0 {
        for (slot, name) in ["TrueValue", "FalseValue", "NullValue"].iter().enumerate() {
            // The object stops reading here, and keeps what it has.
            let Some(line) = member(name) else {
                return Ok(object);
            };
            let Some(value) = stored(&line)? else {
                return Ok(object);
            };
            object.values[slot] = value;
            object.has_read_values = true;
        }
    }
    object.first_day = number("FirstDayOfWeek")?.unwrap_or(0);
    object.first_week = number("FirstWeekOfYear")?.unwrap_or(0);
    if let Some(locale) = number("LCID")? {
        object.locale = locale as u32;
    }
    match number("SubFormatType")? {
        Some(n) => object.sub_format = n,
        // Without this last member the object sets its locale to zero.
        None => object.locale = 0,
    }
    Ok(object)
}

fn long(v: &Value<'_>) -> Result<Option<i32>, FormError> {
    Ok(match v.member()? {
        Member::Whole(n) => Some(n),
        Member::Real(n) => n.whole().and_then(|n| i32::try_from(n).ok()),
        Member::Text => coerce::long(&Source::Text(&v.characters()?)),
        Member::Blob => None,
    })
}

fn text(v: &Value<'_>, point: char) -> Result<Vec<u16>, FormError> {
    Ok(match v.member()? {
        Member::Text => v.characters()?.encode_utf16().collect(),
        Member::Blob => unreachable!("not asked of data in the companion file"),
        Member::Whole(n) => n.to_string().encode_utf16().collect(),
        Member::Real(n) => n.text(point).encode_utf16().collect(),
    })
}

/// The value a line gives, or `None` if the object does not take it: what a companion
/// file holds, other than a string, is an object or an array.
fn stored(v: &Value<'_>) -> Result<Option<Stored>, FormError> {
    Ok(match v.member()? {
        Member::Text => Some(Stored::Text(v.characters()?.encode_utf16().collect())),
        Member::Blob => None,
        Member::Whole(n) => Some(Stored::Number(StoredNumber::Whole(n))),
        Member::Real(n) => Some(Stored::Number(StoredNumber::Real(n))),
    })
}

/// The sixteen bytes of a value: its type, then what the type holds. A string is
/// written after them, and the parts a type does not use are zero.
fn variant(value: &Stored) -> [u8; 16] {
    let mut out = [0; 16];
    let (kind, data): (u16, Vec<u8>) = match *value {
        Stored::Boolean(true) => (11, vec![0xFF; 4]),
        Stored::Boolean(false) => (11, Vec::new()),
        Stored::Text(_) => (8, Vec::new()),
        Stored::Number(StoredNumber::Whole(n)) => match i16::try_from(n) {
            Ok(n) => (2, n.to_le_bytes().to_vec()),
            Err(_) => (3, n.to_le_bytes().to_vec()),
        },
        Stored::Number(StoredNumber::Real(Number::Single(n))) => (4, n.to_le_bytes().to_vec()),
        Stored::Number(StoredNumber::Real(Number::Double(n))) => (5, n.to_le_bytes().to_vec()),
        Stored::Number(StoredNumber::Real(Number::Currency(n))) => (6, n.to_le_bytes().to_vec()),
        Stored::Number(StoredNumber::Real(Number::Decimal {
            negative,
            mantissa,
            scale,
        })) => {
            // A decimal fills the whole value: scale, sign, high part, low part.
            out[2] = scale;
            out[3] = if negative { 0x80 } else { 0 };
            out[4..8].copy_from_slice(&((mantissa >> 64) as u32).to_le_bytes());
            out[8..].copy_from_slice(&(mantissa as u64).to_le_bytes());
            (14, Vec::new())
        }
    };
    out[..2].copy_from_slice(&kind.to_le_bytes());
    if kind != 14 {
        out[8..8 + data.len()].copy_from_slice(&data);
    }
    out
}

/// Ten numbers, the format, for a Boolean format the three values, the locale and the
/// sub-format type. What the object never sets (the string lengths it has no string
/// for, and the unused parts of a value) is zero.
fn write(object: &DataFormat) -> Result<Vec<u8>, FormError> {
    let length = |s: &[u16]| u32::try_from(s.len()).map_err(|_| FormError::TooLong);
    let stores_values = object.has_values != 0 && object.format_type == BOOLEAN_FORMAT;
    let mut lengths = [0; 3];
    if object.has_values != 0 {
        for (stored, value) in lengths.iter_mut().zip(&object.values) {
            if let Stored::Text(text) = value {
                *stored = length(text)?;
            }
        }
    }
    let mut out = Vec::new();
    for number in [
        SIGNATURE,
        VERSION,
        object.format_type as u32,
        object.first_day as u32,
        object.first_week as u32,
        length(&object.format)?,
        u32::from(stores_values),
        lengths[0],
        lengths[1],
        lengths[2],
    ] {
        out.extend_from_slice(&number.to_le_bytes());
    }
    out.extend(object.format.iter().flat_map(|u| u.to_le_bytes()));
    if stores_values {
        for value in &object.values {
            out.extend_from_slice(&variant(value));
            if let Stored::Text(text) = value {
                out.extend(text.iter().flat_map(|u| u.to_le_bytes()));
            }
        }
    }
    out.extend_from_slice(&object.locale.to_le_bytes());
    out.extend_from_slice(&object.sub_format.to_le_bytes());
    Ok(out)
}
