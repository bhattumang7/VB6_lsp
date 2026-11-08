//! Image lists stored in a .NET WinForms resource file (`.resx`).
//!
//! A list is kept as a base64 entry named `<list>.ImageStream`: a binary-serialized object whose
//! `Data` member is a run-length coded native image list stream (list header, colour strip, and for
//! masked lists a mask strip, both uncompressed bitmaps). The list's `ImageSize`, `ColorDepth` and
//! `TransparentColor` are read from `<list>.<Property>` entries of the same file or from the
//! designer source file, which is also the only place the image key names are kept
//! (`Images.SetKeyName(index, key)`).
//!
//! * [`read_image_lists`] reads every list of a resource file into RGBA images.
//! * [`encode_png`] writes one image as PNG.

mod error;
mod export;
mod native;
mod properties;
mod resx;
mod streamer;

use base64::Engine;

pub use error::ImageListError;
pub use export::{image_file_name, index_json};
pub use native::ListHeader;
pub use properties::{parse_colour, ColourSetting, ListProperties, PropertyMap};

/// Suffix of the entry that holds a list's stream.
const STREAM_ENTRY_SUFFIX: &str = ".ImageStream";

/// Where the transparency of a list's images came from.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Transparency {
    /// The stream's mask strip.
    Mask,
    /// The alpha channel of a 32-bit colour strip.
    Alpha,
    /// The list's transparent colour, applied as a colour key.
    ColourKey,
    /// The images are opaque.
    None,
}

impl Transparency {
    /// Name used in the JSON index.
    pub fn as_str(self) -> &'static str {
        match self {
            Self::Mask => "mask",
            Self::Alpha => "alpha",
            Self::ColourKey => "colour-key",
            Self::None => "none",
        }
    }
}

/// One image of a list.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ListImage {
    pub index: usize,
    /// Key name from the designer source, when one was given for this index.
    pub key: Option<String>,
    pub width: usize,
    pub height: usize,
    /// Row-major RGBA, 8 bits per channel.
    pub rgba: Vec<u8>,
}

/// A decoded image list.
#[derive(Debug, Clone)]
pub struct ImageList {
    pub header: ListHeader,
    /// Bits per pixel of the stream's colour strip.
    pub bits_per_pixel: u16,
    pub transparency: Transparency,
    /// The declared transparent colour could not be interpreted.
    pub unknown_transparent_colour: Option<String>,
    pub properties: ListProperties,
    pub images: Vec<ListImage>,
    /// Key names the designer gives to indexes beyond the images in the stream.
    pub extra_keys: Vec<(usize, String)>,
}

/// The outcome for one `<list>.ImageStream` entry.
#[derive(Debug, Clone)]
pub struct ImageListOutcome {
    pub name: String,
    pub list: Result<ImageList, ImageListError>,
}

/// Read every image list stream of a resource file. `designer` is the text of the designer source
/// file, used for the key names and for properties the resource file does not hold.
pub fn read_image_lists(
    resx_text: &str,
    designer: Option<&str>,
) -> Result<Vec<ImageListOutcome>, ImageListError> {
    let entries = resx::entries(resx_text)?;
    let mut props = PropertyMap::new();
    properties::from_entries(&entries, &mut props);
    if let Some(text) = designer {
        properties::from_designer(text, &mut props);
    }
    Ok(entries
        .iter()
        .filter_map(|e| e.name.strip_suffix(STREAM_ENTRY_SUFFIX).map(|name| (name, e)))
        .map(|(name, entry)| {
            let list_props = props.get(name).cloned().unwrap_or_default();
            ImageListOutcome { name: name.to_string(), list: decode_entry(&entry.value, list_props) }
        })
        .collect())
}

fn decode_entry(base64_text: &str, properties: ListProperties) -> Result<ImageList, ImageListError> {
    let compact: String = base64_text.chars().filter(|c| !c.is_whitespace()).collect();
    let serialized = base64::engine::general_purpose::STANDARD
        .decode(compact)
        .map_err(|e| ImageListError::Base64(e.to_string()))?;
    let stream = streamer::native_stream(&serialized)?;
    let native = native::decode_list(&stream)?;
    build_list(native, properties)
}

fn build_list(native: native::NativeList, properties: ListProperties) -> Result<ImageList, ImageListError> {
    let header = native.header;
    let (cx, cy) = (header.width as usize, header.height as usize);
    let colour = &native.colour;
    if cx == 0 || cy == 0 || colour.width % cx != 0 || colour.height % cy != 0 {
        return Err(ImageListError::Layout(format!(
            "a {}x{} strip does not divide into {cx}x{cy} images",
            colour.width, colour.height
        )));
    }
    let columns = colour.width / cx;
    let rows = colour.height / cy;
    let count = header.count as usize;
    if count > columns * rows {
        return Err(ImageListError::Layout(format!(
            "the header declares {count} images but the {columns}x{rows} grid holds {}",
            columns * rows
        )));
    }
    if let Some(mask) = &native.mask {
        if mask.width != colour.width || mask.height != colour.height || mask.index.is_empty() {
            return Err(ImageListError::Layout(
                "the mask strip does not match the colour strip".to_string(),
            ));
        }
    }

    let (colour_setting, unknown) = match properties.transparent_color.as_deref().map(parse_colour) {
        Some(ColourSetting::Rgb(r, g, b)) => (Some([r, g, b]), None),
        Some(ColourSetting::Unknown(name)) => (None, Some(name)),
        Some(ColourSetting::Transparent) | None => (None, None),
    };
    let transparency = if native.mask.is_some() {
        Transparency::Mask
    } else if colour.has_alpha {
        Transparency::Alpha
    } else if colour_setting.is_some() {
        Transparency::ColourKey
    } else {
        Transparency::None
    };

    let mut images = Vec::with_capacity(count);
    for index in 0..count {
        let (x0, y0) = ((index % columns) * cx, (index / columns) * cy);
        let mut rgba = Vec::with_capacity(cx * cy * 4);
        for y in y0..y0 + cy {
            for x in x0..x0 + cx {
                let at = y * colour.width + x;
                let mut pixel = colour.rgba[at];
                match transparency {
                    Transparency::Mask => {
                        let masked = native.mask.as_ref().is_some_and(|m| m.index[at] != 0);
                        pixel[3] = if masked { 0 } else { 255 };
                    }
                    Transparency::ColourKey => {
                        if colour_setting == Some([pixel[0], pixel[1], pixel[2]]) {
                            pixel[3] = 0;
                        }
                    }
                    Transparency::Alpha | Transparency::None => {}
                }
                rgba.extend_from_slice(&pixel);
            }
        }
        images.push(ListImage { index, key: properties.keys.get(&index).cloned(), width: cx, height: cy, rgba });
    }
    let extra_keys = properties
        .keys
        .iter()
        .filter(|(i, _)| **i >= count)
        .map(|(i, k)| (*i, k.clone()))
        .collect();
    Ok(ImageList {
        bits_per_pixel: colour.bits_per_pixel,
        header,
        transparency,
        unknown_transparent_colour: unknown,
        properties,
        images,
        extra_keys,
    })
}

/// Encode one RGBA image as PNG.
pub fn encode_png(width: usize, height: usize, rgba: &[u8]) -> Result<Vec<u8>, ImageListError> {
    let png_err = |e: png::EncodingError| ImageListError::Png(e.to_string());
    let mut out = Vec::new();
    {
        let mut encoder = png::Encoder::new(&mut out, width as u32, height as u32);
        encoder.set_color(png::ColorType::Rgba);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header().map_err(png_err)?;
        writer.write_image_data(rgba).map_err(png_err)?;
    }
    Ok(out)
}
