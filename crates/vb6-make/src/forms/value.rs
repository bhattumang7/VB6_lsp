//! Reading designer values and the companion records they point at.

use vb6_formats::frm::{BeginBlock, PropValue, Property};
use vb6_formats::frx::records::{
    ItemDataRecord, LenPrefixedBytes, ListRecord, PictureRecord, PropertyPagesRecord,
    StdFontRecord, StringShortBytes,
};
use vb6_formats::frx::{self, FrxReader, FrxRef, FrxValue};

use super::FormError;

/// The bytes of a companion file, by the name the designer section gives it.
pub type Companions<'a> = dyn Fn(&str) -> Option<Vec<u8>> + 'a;

/// One property line of a control, with what is needed to report it.
#[derive(Clone, Copy)]
pub struct Value<'a> {
    control: &'a str,
    property: &'a str,
    text: &'a str,
    companions: &'a Companions<'a>,
}

/// The plain (not `BeginProperty`) line named `name`, if the block has one. Of a repeated
/// line the last one holds.
pub fn find<'a>(
    block: &'a BeginBlock,
    name: &str,
    companions: &'a Companions<'a>,
) -> Option<Value<'a>> {
    find_in(&block.name, &block.properties, name, companions)
}

/// Like [`find`], within a list of lines.
pub fn find_in<'a>(
    control: &'a str,
    properties: &'a [Property],
    name: &str,
    companions: &'a Companions<'a>,
) -> Option<Value<'a>> {
    properties.iter().rev().find_map(|p| match &p.value {
        PropValue::Scalar(text) if p.name.eq_ignore_ascii_case(name) => Some(Value {
            control,
            property: p.name.as_str(),
            text: text.as_str(),
            companions,
        }),
        _ => None,
    })
}

impl<'a> Value<'a> {
    pub fn bad(&self) -> FormError {
        FormError::BadValue {
            control: self.control.to_string(),
            property: self.property.to_string(),
            value: self.text.to_string(),
        }
    }

    pub fn refused(&self) -> FormError {
        FormError::Refused {
            control: self.control.to_string(),
            property: self.property.to_string(),
            value: self.text.to_string(),
        }
    }

    /// A whole number: decimal, or `&H` hexadecimal (16 bits without a trailing `&`).
    pub fn integer(&self) -> Result<i32, FormError> {
        let text = self.text.trim();
        if let Some(hex) = text.strip_prefix("&H").or_else(|| text.strip_prefix("&h")) {
            let (digits, long) = match hex.strip_suffix('&') {
                Some(digits) => (digits, true),
                None => (hex, false),
            };
            let bits = u32::from_str_radix(digits, 16).map_err(|_| self.bad())?;
            return Ok(match u16::try_from(bits) {
                Ok(short) if !long => i32::from(short as i16),
                _ => bits as i32,
            });
        }
        text.parse().map_err(|_| self.bad())
    }

    pub fn short(&self) -> Result<i16, FormError> {
        i16::try_from(self.integer()?).map_err(|_| self.bad())
    }

    pub fn boolean(&self) -> Result<bool, FormError> {
        Ok(self.integer()? != 0)
    }

    pub fn single(&self) -> Result<f32, FormError> {
        let text = self.text.trim();
        if text.starts_with('&') {
            return Ok(self.integer()? as f32);
        }
        match text.parse::<f32>() {
            Ok(v) if v.is_finite() => Ok(v),
            _ => Err(self.bad()),
        }
    }

    /// The number of a menu shortcut, which the line spells without quotes.
    pub fn shortcut(&self) -> Result<i16, FormError> {
        super::shortcut::number(&ansi(self.text)?).ok_or_else(|| self.refused())
    }

    /// The bytes of a string value: quoted in the line, or held in the companion file.
    pub fn string(&self) -> Result<Vec<u8>, FormError> {
        if let Some(reference) = frx::parse_frx_reference(self.text) {
            let dollar = reference.dollar;
            return self.companion(&reference, |r| {
                Ok(if dollar {
                    LenPrefixedBytes::read(r)?.data.to_vec()
                } else {
                    StringShortBytes::read(r)?.data.to_vec()
                })
            });
        }
        let quoted = self
            .text
            .strip_prefix('"')
            .and_then(|t| t.strip_suffix('"'))
            .ok_or_else(|| self.bad())?;
        ansi(&quoted.replace("\"\"", "\""))
    }

    /// The text of a quoted value.
    pub fn characters(&self) -> Result<String, FormError> {
        // Windows-1252 both ways, so that a companion value and a quoted one agree.
        let bytes = self.string()?;
        let mut record = Vec::new();
        LenPrefixedBytes::write(&bytes, &mut record);
        match frx::decode(&record, 0, frx::PropKind::StringLong) {
            Ok(FrxValue::Text(text)) => Ok(text),
            _ => Err(self.bad()),
        }
    }

    /// The picture record the value points at; `None` for an empty one.
    pub fn picture(&self) -> Result<Option<Vec<u8>>, FormError> {
        let Some(data) = self.picture_data()? else {
            return Ok(None);
        };
        let record = PictureRecord {
            clsid: None,
            data: &data,
        };
        let mut out = Vec::new();
        record.write(&mut out);
        Ok(Some(out))
    }

    /// The image the value points at, unframed; `None` for an empty one.
    pub fn picture_data(&self) -> Result<Option<Vec<u8>>, FormError> {
        let reference = frx::parse_frx_reference(self.text).ok_or_else(|| self.bad())?;
        self.companion(&reference, |r| {
            let record = PictureRecord::read(r)?;
            if record.clsid.is_some() {
                unimplemented!("store a picture framed with its class id");
            }
            Ok((!record.data.is_empty()).then(|| record.data.to_vec()))
        })
    }

    pub fn list(&self) -> Result<Vec<Vec<u8>>, FormError> {
        let reference = frx::parse_frx_reference(self.text).ok_or_else(|| self.bad())?;
        self.companion(&reference, |r| Ok(ListRecord::read(r)?.items))
    }

    pub fn item_data(&self) -> Result<Vec<Vec<u8>>, FormError> {
        let reference = frx::parse_frx_reference(self.text).ok_or_else(|| self.bad())?;
        self.companion(&reference, |r| Ok(ItemDataRecord::read(r)?.items))
    }

    pub fn property_pages(&self) -> Result<Vec<Vec<u8>>, FormError> {
        let reference = frx::parse_frx_reference(self.text).ok_or_else(|| self.bad())?;
        self.companion(&reference, |r| Ok(PropertyPagesRecord::read(r)?.pages))
    }

    fn companion<T>(
        &self,
        reference: &FrxRef,
        read: impl FnOnce(&mut FrxReader<'_>) -> Result<T, frx::FrxError>,
    ) -> Result<T, FormError> {
        let bytes = (self.companions)(&reference.file)
            .ok_or_else(|| FormError::MissingCompanion(reference.file.clone()))?;
        let mut reader = FrxReader::new(&bytes);
        reader
            .seek(reference.offset as usize)
            .and_then(|()| read(&mut reader))
            .map_err(FormError::Companion)
    }
}

/// Text in the ANSI code page.
pub fn ansi(text: &str) -> Result<Vec<u8>, FormError> {
    let mut bytes = frx::encode(&FrxValue::Text(text.to_string()), frx::PropKind::StringLong);
    bytes.drain(..4);
    let mut record = Vec::new();
    LenPrefixedBytes::write(&bytes, &mut record);
    // A character outside the code page comes back changed; so would two-byte text.
    match frx::decode(&record, 0, frx::PropKind::StringLong) {
        Ok(FrxValue::Text(back)) if back == text => Ok(bytes),
        _ => Err(FormError::Unmappable(text.to_string())),
    }
}

/// The font a `BeginProperty Font` block describes.
pub fn font(
    control: &str,
    members: &[Property],
    companions: &Companions<'_>,
) -> Result<StdFontRecord, FormError> {
    let member = |name: &str| {
        find_in(control, members, name, companions).ok_or_else(|| FormError::MissingProperty {
            control: control.to_string(),
            property: format!("Font.{name}"),
        })
    };
    let size = member("Size")?;
    let points = f64::from(size.single()?);
    if points < 0.0 {
        return Err(size.bad());
    }
    let style = [
        ("Italic", 0x02),
        ("Underline", 0x04),
        ("Strikethrough", 0x08),
    ];
    let mut flags = 0;
    for (name, bit) in style {
        if member(name)?.boolean()? {
            flags |= bit;
        }
    }
    let name = member("Name")?;
    let face = name.string()?;
    if face.len() > 255 {
        return Err(name.bad());
    }
    Ok(StdFontRecord {
        charset: member("Charset")?.short()? as u16,
        flags,
        weight: member("Weight")?.short()? as u16,
        size_times_10k: (points * 10000.0).round() as u32,
        name: face,
    })
}
