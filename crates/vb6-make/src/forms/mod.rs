//! The binary form data of a compiled program.
//!
//! [`encode_form`] turns the designer section of a form, MDI form, user control, property page
//! or user document, with its companion file, into the bytes the program stores for it:
//!
//! * a header with the object's identifiers (two made for the form, then the one of
//!   its built-in class) and the length of what follows;
//! * the record of the object and, between markers, those of its controls, then its menus.
//!
//! A control of another library or of the project saves itself; what it says is taken from
//! the [`Environment`]. A few property values are not written yet; asking for one panics with
//! what is missing.

pub mod class;
mod coerce;
mod format;
mod number;
mod record;
pub mod scale;
pub mod shortcut;
mod syntax;
pub mod tables;
mod tree;
pub mod value;
mod window;

use std::fmt;

use vb6_formats::frm::{BeginBlock, FrmFile, PropValue};

use class::{Class, Syntax};
use vb6_formats::frx::FrxError;

pub use scale::{
    Axis, ClientArea, Environment, ExternalControl, FormWindow, HalfWidth, InstalledFont,
    ListWindow, Persistence, PictureSize, Scale, ScrollBarMetrics,
};
pub use value::Companions;

/// The two identifiers made for a form each time its project is opened, as the
/// bytes of a GUID in memory.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct FormIdentity {
    /// The form's class identifier; the program's table of forms carries it too.
    pub class_id: [u8; 16],
    /// The second identifier made with it.
    pub secondary_id: [u8; 16],
}

/// Why a designer section cannot be stored.
#[derive(Debug, PartialEq)]
pub enum FormError {
    /// The file has no designer block, or its root is not a form-like object.
    NotAForm,
    UnknownProperty {
        control: String,
        property: String,
    },
    MissingProperty {
        control: String,
        property: String,
    },
    BadValue {
        control: String,
        property: String,
        value: String,
    },
    /// A value the control refuses. The line is logged as a load error, and a program
    /// with a load error is not made.
    Refused {
        control: String,
        property: String,
        value: String,
    },
    /// A property block given for a property that holds no object.
    BlockForValue {
        control: String,
        property: String,
    },
    /// Only Windows can tell whether the control accepts this value.
    NeedsWindows {
        control: String,
        property: String,
    },
    /// The environment does not give the half-width form of this value.
    MissingHalfWidth {
        control: String,
        property: String,
    },
    /// The environment does not give the client area of this control's window.
    MissingClientArea {
        control: String,
    },
    /// The environment does not give the window of this list or combo box.
    MissingListWindow {
        control: String,
    },
    /// The environment does not give the size of this control's picture.
    MissingPictureSize {
        control: String,
    },
    /// The environment does not describe this control of another library or of the
    /// project.
    MissingExternalControl {
        control: String,
    },
    /// The control offers no way to save itself, and a program cannot be made with it.
    NotPersistable {
        control: String,
    },
    MissingCompanion(String),
    Companion(FrxError),
    /// Text with a character the code page does not have.
    Unmappable(String),
    /// A menu inside something other than the root object or a menu.
    MisplacedMenu(String),
    TooManyControls,
    /// A string or list too long for its count.
    TooLong,
}

impl fmt::Display for FormError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            FormError::NotAForm => write!(f, "not a form"),
            FormError::UnknownProperty { control, property } => {
                write!(f, "{control} has no property {property}")
            }
            FormError::MissingProperty { control, property } => {
                write!(f, "{control} does not set {property}")
            }
            FormError::BadValue {
                control,
                property,
                value,
            } => {
                write!(f, "bad value for {property} of {control}: {value}")
            }
            FormError::Refused {
                control,
                property,
                value,
            } => {
                write!(f, "{control} refuses {value} for {property}")
            }
            FormError::BlockForValue { control, property } => {
                write!(f, "{property} of {control} takes no property block")
            }
            FormError::NeedsWindows { control, property } => {
                write!(f, "{property} of {control} can only be checked on Windows")
            }
            FormError::MissingHalfWidth { control, property } => {
                write!(
                    f,
                    "the half-width form of {property} of {control} is not given"
                )
            }
            FormError::MissingClientArea { control } => {
                write!(f, "the client area of {control} is not given")
            }
            FormError::MissingListWindow { control } => {
                write!(f, "the window height of {control} is not given")
            }
            FormError::MissingPictureSize { control } => {
                write!(f, "the picture size of {control} is not given")
            }
            FormError::MissingExternalControl { control } => {
                write!(f, "the control {control} is not described")
            }
            FormError::NotPersistable { control } => write!(f, "{control} cannot be saved"),
            FormError::MissingCompanion(file) => write!(f, "companion file {file} is missing"),
            FormError::Companion(e) => write!(f, "companion file: {e}"),
            FormError::Unmappable(text) => write!(f, "not representable in the code page: {text}"),
            FormError::MisplacedMenu(name) => write!(f, "menu {name} is inside a control"),
            FormError::TooManyControls => write!(f, "too many controls"),
            FormError::TooLong => write!(f, "value too long"),
        }
    }
}

impl std::error::Error for FormError {}

/// `block` with each `Char(n)` measure as the twips it stands for: `n` average
/// characters of the system font. A count out of range stays, and is refused.
fn measured(block: &BeginBlock, environment: &Environment) -> BeginBlock {
    let mut block = block.clone();
    let class = class::Class::by_designer_type(&block.control_type);
    for property in &mut block.properties {
        let Some(syntax) = class.and_then(|c| c.syntax(&property.name)) else {
            continue;
        };
        let per_character = match syntax {
            Syntax::X | Syntax::Width => {
                environment.character_size.0 * environment.twips_per_pixel_x
            }
            Syntax::Y | Syntax::Height => {
                environment.character_size.1 * environment.twips_per_pixel_y
            }
            _ => continue,
        };
        if let PropValue::Scalar(text) = &mut property.value {
            if let Some(Some(count)) = syntax::characters(text) {
                *text = (count * per_character).to_string();
            }
        }
    }
    block.children = block
        .children
        .iter()
        .map(|child| measured(child, environment))
        .collect();
    block
}

/// A number with a fraction as it is read where the decimal symbol is `symbol`: the
/// first `.` stands for the symbol, which may also be written itself. A second `.`
/// is not read. The result is written with `.`.
fn point_number(text: &str, symbol: char) -> Option<String> {
    let text = text.replacen('.', symbol.encode_utf8(&mut [0; 4]), 1);
    (!text.contains('.')).then(|| text.replace(symbol, "."))
}

/// Rewrite the numbers of the font and data format blocks that are not whole, as the
/// user's locale reads them.
fn localize(block: &mut BeginBlock, symbol: char) -> Result<(), FormError> {
    let class = Class::by_designer_type(&block.control_type);
    for property in &mut block.properties {
        let font = class.is_some() && property.name.eq_ignore_ascii_case("Font");
        if !font && !property.name.eq_ignore_ascii_case("DataFormat") {
            continue;
        }
        let PropValue::Bag(members) = &mut property.value else {
            continue;
        };
        for member in members {
            if let PropValue::Scalar(text) = &mut member.value {
                if !text.starts_with('"') && !text.contains(':') && syntax::integer(text).is_none()
                {
                    *text = point_number(text, symbol).ok_or_else(|| FormError::Refused {
                        control: block.name.clone(),
                        property: member.name.clone(),
                        value: text.clone(),
                    })?;
                }
            }
        }
    }
    block
        .children
        .iter_mut()
        .try_for_each(|child| localize(child, symbol))
}

/// The most bytes that are read of a value that is not a quoted string.
const LONGEST_VALUE: usize = 260;

/// Rewrite the values of a designer section that are not strings as they are read:
/// cut to their longest length; in a number with a fraction the first `.` stands for
/// the decimal symbol; with double-byte support they are then taken in half-width.
/// Numbers with a fraction are left written with `.`.
fn normalized(block: &mut BeginBlock, environment: &Environment) -> Result<(), FormError> {
    let class = Class::by_designer_type(&block.control_type);
    let symbol = environment.decimal_symbol;
    for property in &mut block.properties {
        let PropValue::Scalar(text) = &mut property.value else {
            continue;
        };
        let syntax = class.and_then(|c| c.syntax(&property.name));
        if syntax == Some(Syntax::Text) || text.starts_with('"') || text.starts_with("$\"") {
            continue;
        }
        let written = text.clone();
        if let Some((end, _)) = text.char_indices().nth(LONGEST_VALUE) {
            if environment.half_width.is_none() || text.is_ascii() {
                text.truncate(end);
            }
        }
        let fraction = symbol != '.'
            && !text.contains(':')
            && match class {
                Some(_) => matches!(
                    syntax,
                    Some(Syntax::Single | Syntax::X | Syntax::Y | Syntax::Width | Syntax::Height)
                ),
                // The lines every control of another library has.
                None => ["Left", "Top", "Width", "Height"]
                    .iter()
                    .any(|n| n.eq_ignore_ascii_case(&property.name)),
            };
        if fraction {
            *text = text.replacen('.', symbol.encode_utf8(&mut [0; 4]), 1);
        }
        if let Some(known) = &environment.half_width {
            if !text.is_ascii() {
                *text = known
                    .iter()
                    .find(|h| h.text == *text)
                    .ok_or_else(|| FormError::MissingHalfWidth {
                        control: block.name.clone(),
                        property: property.name.clone(),
                    })?
                    .narrow
                    .clone();
            }
        }
        if fraction {
            if text.contains('.') {
                return Err(FormError::Refused {
                    control: block.name.clone(),
                    property: property.name.clone(),
                    value: written,
                });
            }
            *text = text.replace(symbol, ".");
        }
    }
    block
        .children
        .iter_mut()
        .try_for_each(|child| normalized(child, environment))
}

/// The compiled data of the form described by `form`.
pub fn encode_form(
    form: &FrmFile,
    identity: &FormIdentity,
    environment: &Environment,
    companions: &Companions<'_>,
) -> Result<Vec<u8>, FormError> {
    let root = form.root.as_ref().ok_or(FormError::NotAForm)?;
    let old_format = ["1.00", "2.00"].contains(&form.version.as_str());
    let mut root = root.clone();
    if environment.decimal_symbol != '.' {
        localize(&mut root, environment.decimal_symbol)?;
    }
    normalized(&mut root, environment)?;
    let root = &measured(&root, environment);
    let tree = tree::build(root, old_format, environment, companions)?;

    let mdi_child = value::find(root, "MDIChild", companions)
        .map(|v| v.boolean())
        .transpose()?
        .unwrap_or(false);
    let mut out = vec![
        0xFF,
        0xCC,
        0x31,
        if mdi_child { 0x80 } else { 0 },
        tree.highest_id,
    ];
    for identifier in [identity.class_id, identity.secondary_id, tree.class_identifier] {
        out.extend_from_slice(&identifier);
    }
    // Two identifiers that are left empty, then the number an ActiveX designer
    // returns with its saved state, which forms do not have.
    out.extend_from_slice(&[0; 36]);

    let start = out.len();
    out.extend_from_slice(&[0; 4]);
    out.extend_from_slice(&tree.body);
    let length = u32::try_from(out.len() - start).map_err(|_| FormError::TooLong)?;
    out[start..start + 4].copy_from_slice(&length.to_le_bytes());
    Ok(out)
}
