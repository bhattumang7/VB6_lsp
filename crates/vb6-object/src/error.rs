use std::fmt;

use crate::SectionId;

/// Why the object file could not be built.
#[derive(Debug)]
pub enum ObjectError {
    /// The same resource (language, type and name) was added twice.
    DuplicateResource,
    /// A symbol was defined twice at different places.
    DuplicateSymbol(String),
    /// A resource, import or export name is longer than the object can carry.
    NameTooLong(String),
    /// A section was added but never given any content.
    MissingContent(SectionId),
    /// The program has no start address.
    NoEntryPoint,
    Io(std::io::Error),
}

impl fmt::Display for ObjectError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::DuplicateResource => f.write_str("duplicate resource"),
            Self::DuplicateSymbol(name) => write!(f, "symbol defined twice: {name}"),
            Self::NameTooLong(name) => write!(f, "name too long: {name}"),
            Self::MissingContent(section) => write!(f, "section {} has no content", section.0),
            Self::NoEntryPoint => f.write_str("no entry point"),
            Self::Io(e) => e.fmt(f),
        }
    }
}

impl std::error::Error for ObjectError {}

impl From<std::io::Error> for ObjectError {
    fn from(e: std::io::Error) -> Self {
        Self::Io(e)
    }
}
