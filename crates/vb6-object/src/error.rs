use std::fmt;

/// Why the object file could not be built.
#[derive(Debug)]
pub enum ObjectError {
    /// The same resource (language, type and name) was added twice.
    DuplicateResource,
    /// A symbol was defined twice at different places.
    DuplicateSymbol(String),
    Io(std::io::Error),
}

impl fmt::Display for ObjectError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::DuplicateResource => f.write_str("duplicate resource"),
            Self::DuplicateSymbol(name) => write!(f, "symbol defined twice: {name}"),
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
