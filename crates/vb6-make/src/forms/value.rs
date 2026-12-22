//! Reading designer values and the companion records they point at.

use super::coerce::{self, Source};
use super::number::Number;
use encoding_rs::Encoding;
use vb6_formats::frm::{BeginBlock, PropValue, Property};
use vb6_formats::frx::records::{
    ItemDataRecord, LenPrefixedBytes, ListRecord, PictureRecord, PropertyPagesRecord,
    StdFontRecord, StringShortBytes,
};
use vb6_formats::frx::{self, FrxReader, FrxRef};

use super::{syntax, FormError};

/// The bytes of a companion file, by the name the designer section gives it.
pub type Companions<'a> = dyn Fn(&str) -> Option<Vec<u8>> + 'a;

/// What the lines are read with: the companion files and the ANSI code page.
#[derive(Clone, Copy)]
pub struct Files<'a> {
    pub companions: &'a Companions<'a>,
    pub code_page: &'static Encoding,
    /// See [`super::Environment::capitals`].
    pub capitals: &'a [Option<u8>; 256],
}

/// One property line of a control, with what is needed to report it.
#[derive(Clone, Copy)]
pub struct Value<'a> {
    control: &'a str,
    property: &'a str,
    text: &'a str,
    companions: Files<'a>,
}

/// The plain (not `BeginProperty`) line named `name`, if the block has one. Of a repeated
/// line the last one holds.
pub fn find<'a>(
    block: &'a BeginBlock,
    name: &str,
    companions: Files<'a>,
) -> Option<Value<'a>> {
    find_in(&block.name, &block.properties, name, companions)
}

/// Like [`find`], within a list of lines.
pub fn find_in<'a>(
    control: &'a str,
    properties: &'a [Property],
    name: &str,
    companions: Files<'a>,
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
    fn ansi(&self, text: &str) -> Result<Vec<u8>, FormError> {
        ansi(text, self.companions.code_page)
    }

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
        super::shortcut::number(&self.ansi(self.text)?, self.companions.capitals).ok_or_else(|| self.refused())
    }

    /// The bytes of a string value: quoted in the line, or held in the companion file.
    pub fn string(&self) -> Result<Vec<u8>, FormError> {
        if let Some(reference) = frx::parse_frx_reference(self.text) {
            let dollar = reference.dollar;
            return self.companion(&reference, |r| {
                Ok(if dollar {
                    // Such a string ends at its first NUL.
                    let data = LenPrefixedBytes::read(r)?.data;
                    data.split(|&b| b == 0).next().unwrap_or_default().to_vec()
                } else {
                    StringShortBytes::read(r)?.data.to_vec()
                })
            });
        }
        let quoted = self
            .text
            .strip_prefix('$')
            .unwrap_or(self.text)
            .strip_prefix('"')
            .and_then(|t| t.strip_suffix('"'))
            .ok_or_else(|| self.bad())?;
        self.ansi(&quoted.replace("\"\"", "\""))
    }

    /// The text of a quoted value.
    pub fn characters(&self) -> Result<String, FormError> {
        let bytes = self.string()?;
        match self
            .companions
            .code_page
            .decode_without_bom_handling_and_without_replacement(&bytes)
        {
            Some(text) => Ok(text.into_owned()),
            None => unimplemented!("widen bytes that are no text of the ANSI code page"),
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
        let bytes = (self.companions.companions)(&reference.file)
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
pub fn ansi(text: &str, code_page: &'static Encoding) -> Result<Vec<u8>, FormError> {
    let (bytes, _, unmappable) = code_page.encode(text);
    // A character the code page has only a substitute for comes back changed.
    let back = code_page.decode_without_bom_handling(&bytes).0;
    if unmappable || back != text {
        return Err(FormError::Unmappable(text.to_string()));
    }
    Ok(bytes.into_owned())
}

/// What a line of a property block holds, before the object converts it to the type
/// of its member.
pub(super) enum Member {
    Text,
    Whole(i32),
    /// A number with a fraction or an exponent, or too large for [`Member::Whole`].
    Real(Number),
    /// Data held in the companion file, which converts to no text or number.
    Blob,
}

/// A real number as a property block writes it: an optional minus sign, digits with
/// an optional point, and an optional exponent after `E` or `D`, with nothing around
/// them.
fn decimal(text: &str) -> Option<Number> {
    let (negative, rest) = match text.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, text),
    };
    let (number, exponent) = match rest.split_once(['e', 'E', 'd', 'D']) {
        Some((number, exponent)) => (number, Some(exponent)),
        None => (rest, None),
    };
    let (whole, fraction) = number.split_once('.').unwrap_or((number, ""));
    let digits = |s: &str| s.bytes().all(|b| b.is_ascii_digit());
    if !digits(whole) || !digits(fraction) || (whole.is_empty() && fraction.is_empty()) {
        return None;
    }
    let power = match exponent {
        None => 0,
        Some(e) => {
            let (down, e) = match e.strip_prefix('-') {
                Some(e) => (true, e),
                None => (false, e.strip_prefix('+').unwrap_or(e)),
            };
            if e.is_empty() || !digits(e) {
                return None;
            }
            // Digits that do not fit are beyond every type, whatever their value.
            let power = e.parse::<i64>().unwrap_or(i64::MAX);
            if down {
                -power
            } else {
                power
            }
        }
    };
    Number::new(negative, whole, fraction, power)
}

impl<'a> Value<'a> {
    pub(super) fn member(&self) -> Result<Member, FormError> {
        if let Some(reference) = frx::parse_frx_reference(self.text) {
            // With a `$`, what the companion file holds is the string itself.
            if reference.dollar {
                self.string()?;
                return Ok(Member::Text);
            }
            let file = (self.companions.companions)(&reference.file)
                .ok_or_else(|| FormError::MissingCompanion(reference.file.clone()))?;
            // Nothing can be held past the end of the file.
            if reference.offset as usize > file.len() {
                return Err(self.refused());
            }
            return Ok(Member::Blob);
        }
        if self.text.starts_with('"') || self.text.starts_with('$') {
            return Ok(Member::Text);
        }
        if let Some(number) = syntax::integer(self.text) {
            return Ok(Member::Whole(number));
        }
        if let Some(number) = decimal(self.text) {
            return Ok(Member::Real(number));
        }
        // Anything else is a load error.
        Err(self.refused())
    }

    /// The member as a Boolean. `None` if it does not convert, which leaves the font
    /// as it was.
    fn member_flag(&self) -> Result<Option<bool>, FormError> {
        Ok(match self.member()? {
            Member::Whole(n) => Some(n != 0),
            Member::Real(n) => Some(!n.is_zero()),
            Member::Text => coerce::boolean(&Source::Text(&self.characters()?)),
            Member::Blob => None,
        })
    }

    /// The member as a 16-bit number, or `None` if it is out of that range.
    fn member_short(&self) -> Result<Option<i16>, FormError> {
        Ok(match self.member()? {
            Member::Whole(n) => i16::try_from(n).ok(),
            Member::Real(n) => n.whole().and_then(|n| i16::try_from(n).ok()),
            Member::Text => coerce::integer(&Source::Text(&self.characters()?)),
            Member::Blob => None,
        })
    }

    /// A 16-bit member the font takes from zero to `largest`.
    fn member_unsigned(&self, largest: u16) -> Result<Option<u16>, FormError> {
        self.member_short()?
            .map(|n| {
                u16::try_from(n)
                    .ok()
                    .filter(|&n| n <= largest)
                    .ok_or_else(|| self.refused())
            })
            .transpose()
    }

    /// A size in points as a currency value, ten-thousandths, on a screen of `dpi`
    /// dots to the inch. `None` if it does not convert.
    fn member_size(&self, dpi: u64) -> Result<Option<u32>, FormError> {
        let ten_thousandths = match self.member()? {
            Member::Whole(n) => Some(i64::from(n) * 10_000),
            Member::Real(n) => n.currency(),
            Member::Text => coerce::currency(&Source::Text(&self.characters()?)),
            Member::Blob => None,
        };
        ten_thousandths
            .map(|n| {
                u64::try_from(n)
                    .ok()
                    .filter(|&n| takes_size(n, dpi))
                    .and_then(|n| u32::try_from(n).ok())
                    .ok_or_else(|| self.refused())
            })
            .transpose()
    }

    /// The member as a string. `None` for one that does not convert.
    fn member_string(&self) -> Result<Option<Vec<u8>>, FormError> {
        let number = match self.member()? {
            Member::Text => return self.string().map(Some),
            Member::Blob => return Ok(None),
            Member::Whole(n) => Source::Whole(n),
            Member::Real(n) => Source::Real(n),
        };
        coerce::string(&number)
            .map(|units| {
                let text = String::from_utf16(&units).map_err(|_| self.bad())?;
                self.ansi(&text)
            })
            .transpose()
    }
}

/// Whether a font takes this size, in ten-thousandths of a point, on a screen of `dpi`
/// dots to the inch.
pub fn takes_size(ten_thousandths: u64, dpi: u64) -> bool {
    ten_thousandths > 0
        && ten_thousandths <= LARGEST_SIZE
        && ten_thousandths / 10_000 * dpi < LARGEST_HEIGHT
}

/// The longest face name, in characters, that a font takes.
const LONGEST_FACE: usize = 31;
/// The most bytes of a face name that a stored font takes.
const LONGEST_STORED_FACE: usize = 32;
/// The largest size of a font: 65535 points, in ten-thousandths.
const LARGEST_SIZE: u64 = 655_350_000;
/// A font's height on the screen, in dots, stays below this.
const LARGEST_HEIGHT: u64 = 0x24_0000;

/// Every member of a property block has to read as a text or a number, whether or
/// not the object has a use for it.
pub fn check_members(
    control: &str,
    members: &[Property],
    companions: Files<'_>,
) -> Result<(), FormError> {
    for property in members {
        if let PropValue::Scalar(text) = &property.value {
            Value {
                control,
                property: property.name.as_str(),
                text,
                companions,
            }
            .member()?;
        }
    }
    Ok(())
}

/// The font `start` with the members of a `BeginProperty Font` block put into it. A
/// member the block lacks, or whose value does not convert, stays as it was.
pub fn font(
    control: &str,
    members: &[Property],
    start: &StdFontRecord,
    dpi: u64,
    companions: Files<'_>,
) -> Result<StdFontRecord, FormError> {
    // Of two members with one name, the first is read.
    let member = |name: &str| {
        members
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(name))
            .and_then(|p| find_in(control, std::slice::from_ref(p), name, companions))
    };
    let mut font = start.clone();
    if let Some(name) = member("Name") {
        if let Some(face) = name.member_string()? {
            let wide = |bytes: &[u8]| {
                companions
                    .code_page
                    .decode_without_bom_handling(bytes)
                    .0
                    .into_owned()
            };
            if wide(&face).encode_utf16().count() > LONGEST_FACE {
                return Err(name.refused());
            }
            if face.len() > LONGEST_STORED_FACE {
                unimplemented!("store a face name longer than 32 bytes of the ANSI code page");
            }
            // A name that differs only in case keeps the spelling the font has.
            if !wide(&face).eq_ignore_ascii_case(&wide(&font.name)) {
                font.name = face;
            }
        }
    }
    if let Some(size) = member("Size") {
        if let Some(n) = size.member_size(dpi)? {
            font.size_times_10k = n;
        }
    }
    if let Some(charset) = member("Charset") {
        if let Some(n) = charset.member_unsigned(255)? {
            font.charset = n;
        }
    }
    if let Some(weight) = member("Weight") {
        if let Some(n) = weight.member_unsigned(1000)? {
            font.weight = n;
        }
    }
    for (name, bit) in [
        ("Underline", 0x04),
        ("Italic", 0x02),
        ("Strikethrough", 0x08),
    ] {
        if let Some(style) = member(name) {
            match style.member_flag()? {
                Some(true) => font.flags |= bit,
                Some(false) => font.flags &= !bit,
                None => {}
            }
        }
    }
    Ok(font)
}
