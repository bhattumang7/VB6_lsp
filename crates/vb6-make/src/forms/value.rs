//! Reading designer values and the companion records they point at.

use vb6_formats::frm::{BeginBlock, PropValue, Property};
use vb6_formats::frx::records::{
    ItemDataRecord, LenPrefixedBytes, ListRecord, PictureRecord, PropertyPagesRecord,
    StdFontRecord, StringShortBytes,
};
use vb6_formats::frx::{self, FrxReader, FrxRef, FrxValue};

use super::{syntax, FormError};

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

    /// A whole number, a colour by name, or zero and one from `True` and `False`.
    pub fn integer(&self) -> Result<i32, FormError> {
        syntax::color(self.text)
            .or_else(|| syntax::boolean(self.text).map(i32::from))
            .ok_or_else(|| self.refused())
    }

    pub fn short(&self) -> Result<i16, FormError> {
        i16::try_from(self.integer()?).map_err(|_| self.refused())
    }

    pub fn boolean(&self) -> Result<bool, FormError> {
        Ok(self.integer()? != 0)
    }

    pub fn single(&self) -> Result<f32, FormError> {
        syntax::single(self.text).ok_or_else(|| self.refused())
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

    /// What the program stores for the picture the value points at; `None` for an
    /// empty one.
    pub fn picture(&self) -> Result<Option<Vec<u8>>, FormError> {
        Ok(match self.image()? {
            Image::None => None,
            Image::DefaultIcon => Some(DEFAULT_ICON.to_le_bytes().to_vec()),
            Image::Data(data) => {
                let record = PictureRecord {
                    clsid: None,
                    data: &data,
                };
                let mut out = Vec::new();
                record.write(&mut out);
                Some(out)
            }
        })
    }

    /// The image the value points at, unframed, or `None` for an empty one. The
    /// default icon has no data of its own.
    pub fn picture_data(&self) -> Result<Option<Vec<u8>>, FormError> {
        Ok(match self.image()? {
            Image::None => None,
            Image::DefaultIcon => Some(Vec::new()),
            Image::Data(data) => Some(data),
        })
    }

    fn image(&self) -> Result<Image, FormError> {
        let reference = frx::parse_frx_reference(self.text).ok_or_else(|| self.bad())?;
        let image = self.companion(&reference, |r| {
            // A length of -1 asks for the built-in icon.
            let start = r.pos();
            if r.read_u32_le()? == DEFAULT_ICON {
                return Ok(Some(Image::DefaultIcon));
            }
            r.seek(start)?;
            let record = PictureRecord::read(r)?;
            // The picture loader takes image data only, not a class id before it.
            Ok(match (record.clsid, record.data) {
                (Some(_), _) => None,
                (None, []) => Some(Image::None),
                (None, data) => Some(Image::Data(data.to_vec())),
            })
        })?;
        image.ok_or_else(|| self.refused())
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

/// The length that stands for the built-in icon, in a companion file and in the
/// program.
const DEFAULT_ICON: u32 = u32::MAX;

enum Image {
    None,
    DefaultIcon,
    Data(Vec<u8>),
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

/// What a line of a property block holds, before the object converts it to the type
/// of its member.
enum Member {
    Text,
    Whole(i32),
    /// A number with a sign, a fraction or an exponent: its digits.
    Real(Decimal),
}

struct Decimal {
    negative: bool,
    whole: String,
    fraction: String,
    exponent: bool,
}

/// A real number as a property block writes it: an optional minus sign, digits with
/// an optional point, and an optional exponent, with nothing around them.
fn decimal(text: &str) -> Option<Decimal> {
    let (negative, rest) = match text.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, text),
    };
    let (number, exponent) = match rest.split_once(['e', 'E']) {
        Some((number, exponent)) => (number, Some(exponent)),
        None => (rest, None),
    };
    let (whole, fraction) = number.split_once('.').unwrap_or((number, ""));
    let digits = |s: &str| s.bytes().all(|b| b.is_ascii_digit());
    let exponent_read = exponent.is_none_or(|e| {
        let e = e.strip_prefix(['+', '-']).unwrap_or(e);
        !e.is_empty() && digits(e)
    });
    if !digits(whole) || !digits(fraction) || (whole.is_empty() && fraction.is_empty()) {
        return None;
    }
    exponent_read.then(|| Decimal {
        negative,
        whole: whole.to_string(),
        fraction: fraction.to_string(),
        exponent: exponent.is_some(),
    })
}

impl<'a> Value<'a> {
    fn member(&self) -> Result<Member, FormError> {
        if self.text.starts_with('"') {
            return Ok(Member::Text);
        }
        if self.text.contains(':') {
            unimplemented!("a property block member held in a companion file");
        }
        if let Some(number) = syntax::integer(self.text) {
            return Ok(Member::Whole(number));
        }
        if let Some(number) = decimal(self.text) {
            return Ok(Member::Real(number));
        }
        if self.text.contains(['d', 'D']) && self.text.starts_with(|c: char| c.is_ascii_digit()) {
            unimplemented!("a number with a `D` exponent in a property block");
        }
        // Anything else is a load error.
        Err(self.refused())
    }

    fn member_flag(&self) -> Result<bool, FormError> {
        Ok(match self.member()? {
            Member::Whole(n) => n != 0,
            Member::Real(d) if !d.exponent => {
                d.whole.bytes().chain(d.fraction.bytes()).any(|b| b != b'0')
            }
            _ => unimplemented!("conversion of {} to a Boolean member", self.text),
        })
    }

    fn member_short(&self) -> Result<i16, FormError> {
        let number = match self.member()? {
            Member::Whole(n) => i16::try_from(n).ok(),
            Member::Real(d) if !d.exponent && d.fraction.bytes().all(|b| b == b'0') => {
                let sign = if d.negative { "-" } else { "" };
                format!("{sign}0{}", d.whole).parse().ok()
            }
            _ => None,
        };
        Ok(number.unwrap_or_else(|| unimplemented!("conversion of {} to a 16-bit member", self.text)))
    }

    /// A size in points as a currency value: ten-thousandths.
    fn member_size(&self) -> Result<u32, FormError> {
        let ten_thousandths = match self.member()? {
            Member::Whole(n) if n >= 0 => u64::try_from(n).ok().map(|n| n * 10_000),
            Member::Real(d) if !d.exponent && d.fraction.len() <= 4 => {
                let digits = format!("0{}{:0<4}", d.whole, d.fraction);
                digits.parse::<u64>().ok().filter(|&n| !d.negative || n == 0)
            }
            Member::Real(d) if !d.negative => None,
            Member::Text => None,
            _ => return Err(self.bad()),
        };
        Ok(ten_thousandths
            .and_then(|n| u32::try_from(n).ok())
            .unwrap_or_else(|| unimplemented!("conversion of {} to a font size", self.text)))
    }
}

/// The font a `BeginProperty Font` block describes.
pub fn font(
    control: &str,
    members: &[Property],
    companions: &Companions<'_>,
) -> Result<StdFontRecord, FormError> {
    let member = |name: &str| {
        let mut named = members
            .iter()
            .filter(|p| p.name.eq_ignore_ascii_case(name));
        if named.nth(1).is_some() {
            unimplemented!("which of two members called {name} a property block gives");
        }
        find_in(control, members, name, companions).ok_or_else(|| FormError::MissingProperty {
            control: control.to_string(),
            property: format!("Font.{name}"),
        })
    };
    let size_times_10k = member("Size")?.member_size()?;
    let style = [
        ("Italic", 0x02),
        ("Underline", 0x04),
        ("Strikethrough", 0x08),
    ];
    let mut flags = 0;
    for (name, bit) in style {
        if member(name)?.member_flag()? {
            flags |= bit;
        }
    }
    let name = member("Name")?;
    let Member::Text = name.member()? else {
        unimplemented!("conversion of a number to a font name");
    };
    let face = name.string()?;
    if face.len() > 255 {
        return Err(name.bad());
    }
    Ok(StdFontRecord {
        charset: member("Charset")?.member_short()? as u16,
        flags,
        weight: member("Weight")?.member_short()? as u16,
        size_times_10k,
        name: face,
    })
}
