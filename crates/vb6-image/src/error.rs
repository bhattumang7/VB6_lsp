use std::fmt;

use vb6_object::ObjectError;

/// Why a program image could not be produced.
#[derive(Debug)]
pub enum ImageError {
    Object(ObjectError),
    /// A record's content contradicts its kind.
    Record(&'static str),
}

impl fmt::Display for ImageError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Object(e) => e.fmt(f),
            Self::Record(what) => write!(f, "bad table record: {what}"),
        }
    }
}

impl std::error::Error for ImageError {}

impl From<ObjectError> for ImageError {
    fn from(e: ObjectError) -> Self {
        Self::Object(e)
    }
}
