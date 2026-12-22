use std::fmt;

/// A reference to a symbol nothing defines.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Unresolved {
    pub symbol: String,
    /// The object that refers to it.
    pub object: String,
}

/// Why the program could not be linked.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum LinkError {
    Unresolved(Vec<Unresolved>),
    DuplicateSymbol {
        symbol: String,
        first: String,
        second: String,
    },
    Malformed {
        object: String,
        reason: &'static str,
    },
    UnsupportedRelocation {
        object: String,
        kind: u16,
    },
    /// The start symbol is not defined.
    MissingEntry(String),
    /// The image does not fit the 32-bit address space.
    OutputTooLarge,
}

impl fmt::Display for LinkError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Unresolved(all) => {
                for (i, one) in all.iter().enumerate() {
                    if i > 0 {
                        f.write_str("\n")?;
                    }
                    write!(
                        f,
                        "{}: unresolved external symbol {}",
                        one.object, one.symbol
                    )?;
                }
                Ok(())
            }
            Self::DuplicateSymbol {
                symbol,
                first,
                second,
            } => {
                write!(f, "{second}: {symbol} already defined in {first}")
            }
            Self::Malformed { object, reason } => write!(f, "{object}: invalid file: {reason}"),
            Self::UnsupportedRelocation { object, kind } => {
                write!(f, "{object}: unsupported relocation type {kind:#x}")
            }
            Self::MissingEntry(symbol) => write!(f, "entry point {symbol} is not defined"),
            Self::OutputTooLarge => f.write_str("the image is too large"),
        }
    }
}

impl std::error::Error for LinkError {}
