//! Errors of the image list readers.

use std::fmt;

/// Why an image list could not be read.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ImageListError {
    /// The resource file is not well-formed enough to find its data entries.
    Resx(String),
    /// The text of a data entry is not valid base64.
    Base64(String),
    /// The serialized object holds no image list stream.
    NotAnImageListStreamer,
    /// The run-length coded body is cut off.
    Compression(String),
    /// The decoded data does not begin with the image list signature.
    NotAnImageList,
    /// A part of the stream ends early; the text names the part.
    Truncated(&'static str),
    /// A bitmap of the stream uses something the reader does not handle.
    Bitmap(String),
    /// The strip does not hold the number of images the header declares.
    Layout(String),
    /// PNG encoding failed.
    Png(String),
}

impl fmt::Display for ImageListError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Resx(m) => write!(f, "resource file: {m}"),
            Self::Base64(m) => write!(f, "base64: {m}"),
            Self::NotAnImageListStreamer => write!(f, "the object holds no image list stream"),
            Self::Compression(m) => write!(f, "image list stream compression: {m}"),
            Self::NotAnImageList => write!(f, "the data is not an image list stream"),
            Self::Truncated(part) => write!(f, "the stream ends inside {part}"),
            Self::Bitmap(m) => write!(f, "bitmap: {m}"),
            Self::Layout(m) => write!(f, "image strip: {m}"),
            Self::Png(m) => write!(f, "png: {m}"),
        }
    }
}

impl std::error::Error for ImageListError {}
