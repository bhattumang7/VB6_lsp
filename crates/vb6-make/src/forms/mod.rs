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

use class::Syntax;
use vb6_formats::frx::FrxError;

pub use scale::{
    Axis, ClientArea, Environment, ExternalControl, FormWindow, InstalledFont, ListWindow,
    Persistence, PictureSize, Scale, ScrollBarMetrics,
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

/// The compiled data of the form described by `form`.
pub fn encode_form(
    form: &FrmFile,
    identity: &FormIdentity,
    environment: &Environment,
    companions: &Companions<'_>,
) -> Result<Vec<u8>, FormError> {
    let root = form.root.as_ref().ok_or(FormError::NotAForm)?;
    let old_format = ["1.00", "2.00"].contains(&form.version.as_str());
    let root = &measured(root, environment);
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
