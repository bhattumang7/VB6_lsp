//! The `DataFormat` object of a bound control: its `BeginProperty` block, and what the
//! object writes into the form data.

use vb6_formats::frm::{Property, PropValue};

use super::value::{self, Companions, Member, Value};
use super::FormError;

const SIGNATURE: u32 = 0x6B26_3850;
const VERSION: u32 = 0x0006_0002;
/// The format type whose True, False and Null values are stored with it.
const BOOLEAN_FORMAT: i32 = 5;

/// What the object holds after it has read its block.
struct DataFormat {
    format_type: i32,
    format: Vec<u16>,
    has_values: i32,
    /// True, False and Null. `None` if the block ends the reading by lacking one of them.
    values: Option<[Vec<u16>; 3]>,
    first_day: i32,
    first_week: i32,
    /// `None` is the locale of the thread that loads the form.
    locale: Option<i32>,
    sub_format: i32,
}

/// The stored object for the members of a block on a control of class `class`, or
/// `None` if it is the format such a control has anyway.
pub(super) fn save(
    control: &str,
    class: &str,
    members: &[Property],
    companions: &Companions<'_>,
) -> Result<Option<Vec<u8>>, FormError> {
    let object = load(control, members, companions)?;
    let default_type = match class {
        "PictureBox" | "Image" => 2,
        "CheckBox" => 4,
        _ => 0,
    };
    // The locale and the sub-format type do not count. Values that were read are
    // strings, which never equal the Boolean values of a new object.
    let is_default = object.format_type == default_type
        && object.format.is_empty()
        && (object.has_values == 0 || object.values.is_none())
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
    companions: &Companions<'_>,
) -> Result<DataFormat, FormError> {
    // Of two members with one name, the first is read.
    let member = |name: &str| {
        members
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(name) && matches!(p.value, PropValue::Scalar(_)))
            .and_then(|p| value::find_in(control, std::slice::from_ref(p), name, companions))
    };
    let number = |name: &str| member(name).map(|v| long(&v)).transpose();
    let mut object = DataFormat {
        format_type: number("Type")?.unwrap_or(0),
        format: member("Format").map(|v| text(&v)).transpose()?.unwrap_or_default(),
        has_values: number("HaveTrueFalseNull")?.unwrap_or(0),
        values: None,
        first_day: 0,
        first_week: 0,
        locale: None,
        sub_format: 0,
    };
    if object.has_values != 0 {
        let mut values: [Vec<u16>; 3] = Default::default();
        for (value, name) in values
            .iter_mut()
            .zip(["TrueValue", "FalseValue", "NullValue"])
        {
            // The object stops reading here, and keeps what a new one has.
            let Some(line) = member(name) else {
                return Ok(object);
            };
            *value = text(&line)?;
        }
        object.values = Some(values);
    }
    object.first_day = number("FirstDayOfWeek")?.unwrap_or(0);
    object.first_week = number("FirstWeekOfYear")?.unwrap_or(0);
    object.locale = number("LCID")?;
    match number("SubFormatType")? {
        Some(n) => object.sub_format = n,
        // Without this last member the object sets its locale to zero.
        None => object.locale = Some(0),
    }
    Ok(object)
}

fn long(v: &Value<'_>) -> Result<i32, FormError> {
    match v.member()? {
        Member::Whole(n) => Ok(n),
        _ => unimplemented!("conversion of a data format member to a whole number"),
    }
}

fn text(v: &Value<'_>) -> Result<Vec<u16>, FormError> {
    let Member::Text = v.member()? else {
        unimplemented!("conversion of a number to a data format string");
    };
    Ok(v.characters()?.encode_utf16().collect())
}

/// Ten numbers, the format, for a Boolean format the three values, the locale and the
/// sub-format type. What the object never sets (the string lengths it has no string
/// for, and the unused parts of a value) is zero.
fn write(object: &DataFormat) -> Result<Vec<u8>, FormError> {
    let Some(locale) = object.locale else {
        unimplemented!("the locale of the thread for a data format without `LCID`");
    };
    let length = |s: &[u16]| u32::try_from(s.len()).map_err(|_| FormError::TooLong);
    let values = object.values.as_ref();
    let stores_values = object.has_values != 0 && object.format_type == BOOLEAN_FORMAT;
    let mut lengths = [0; 3];
    if let Some(values) = values {
        for (stored, value) in lengths.iter_mut().zip(values) {
            *stored = length(value)?;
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
    if let Some(values) = values.filter(|_| stores_values) {
        for value in values {
            // A string value: its type, then the string. The reader takes nothing else
            // from these sixteen bytes.
            let mut variant = [0; 16];
            variant[0] = 8;
            out.extend_from_slice(&variant);
            out.extend(value.iter().flat_map(|u| u.to_le_bytes()));
        }
    }
    out.extend_from_slice(&locale.to_le_bytes());
    out.extend_from_slice(&object.sub_format.to_le_bytes());
    Ok(out)
}
