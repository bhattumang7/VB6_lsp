//! What a built-in class saves into the compiled form data.

/// A built-in class.
#[derive(Debug)]
pub struct Class {
    /// Name after the `VB.` of the designer type.
    pub name: &'static str,
    /// The type byte of its control record.
    pub type_code: u8,
    /// Whether it has its own coordinate system for the controls placed on it.
    pub own_scale: bool,
    /// The saved properties, in the order they are stored.
    pub properties: &'static [Property],
    /// Every property the class knows, saved or not, with how its lines are read.
    pub names: &'static [(&'static str, Syntax)],
    /// The properties that refuse some designer values.
    pub limits: &'static [(&'static str, Limit)],
}

/// How the text of a designer line is read.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Syntax {
    /// The line has no effect.
    Ignored,
    /// A quoted string.
    Text,
    Byte,
    Int,
    Long,
    Bool,
    Color,
    Single,
    /// A horizontal position in the container's units.
    X,
    Y,
    Width,
    Height,
    /// The place in a control array.
    Index,
    /// Only a reference into a companion file.
    Picture,
    /// An object, which no plain line gives.
    Other,
}

/// What a property accepts.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Limit {
    /// A number from zero to this one.
    Value(u8),
    /// Text of at most this many bytes.
    Length(u16),
}

impl Class {
    /// The class a designer type such as `VB.TextBox` names.
    pub fn by_designer_type(designer_type: &str) -> Option<&'static Class> {
        let (library, name) = designer_type.split_once('.')?;
        if !library.eq_ignore_ascii_case("VB") {
            return None;
        }
        super::tables::CLASSES
            .iter()
            .find(|c| c.name.eq_ignore_ascii_case(name))
    }

    /// Whether the class has a property of this name.
    pub fn knows(&self, property: &str) -> bool {
        self.syntax(property).is_some()
    }

    /// How a line of the property of this name is read, if the class has one.
    pub fn syntax(&self, property: &str) -> Option<Syntax> {
        self.names
            .iter()
            .find(|(name, _)| name.eq_ignore_ascii_case(property))
            .map(|&(_, syntax)| syntax)
    }

    /// What the property of this name accepts, if it refuses anything.
    pub fn limit(&self, property: &str) -> Option<Limit> {
        self.limits
            .iter()
            .find(|(name, _)| name.eq_ignore_ascii_case(property))
            .map(|&(_, limit)| limit)
    }

    /// Whether controls of this class have no window of their own.
    pub fn is_windowless(&self) -> bool {
        matches!(self.name, "Label" | "Shape" | "Line" | "Image" | "OLE")
    }

    /// Whether the class is a designer's root object.
    pub fn is_form(&self) -> bool {
        self.root_identifier().is_some()
    }

    /// The identifier of a root class, `{33ADxxxx-6699-11CF-B70C-00AA0060D393}`,
    /// as the bytes of a GUID in memory.
    pub fn root_identifier(&self) -> Option<[u8; 16]> {
        let first: u32 = match self.name {
            "Form" => 0x33AD_4F3A,
            "MDIForm" => 0x33AD_4F72,
            "UserControl" => 0x33AD_5012,
            "PropertyPage" => 0x33AD_501A,
            "UserDocument" => 0x33AD_5022,
            _ => return None,
        };
        let mut identifier = [
            0, 0, 0, 0, 0x99, 0x66, 0xCF, 0x11, 0xB7, 0x0C, 0x00, 0xAA, 0x00, 0x60, 0xD3, 0x93,
        ];
        identifier[..4].copy_from_slice(&first.to_le_bytes());
        Some(identifier)
    }
}

/// One saved property.
#[derive(Debug)]
pub struct Property {
    /// The byte that introduces the value.
    pub code: u8,
    pub name: &'static str,
    pub kind: Kind,
    /// The value that is not stored; `None` when the property is always stored.
    pub default: Option<DefaultValue>,
}

/// How a value is stored.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Kind {
    /// Length, bytes, NUL.
    Str,
    /// Character count, UTF-16.
    Wide,
    Int,
    Long,
    Bool,
    Byte,
    Single,
    /// A horizontal position in the container's units, stored in twips.
    X,
    Y,
    Width,
    Height,
    Picture,
    /// Left, top, width and height together.
    Position,
    /// The client area of a form.
    ClientRect,
    /// The window text: a caption or an edit text.
    Text,
    /// The edit text of a combo box, which a drop-down list does not have.
    ComboText,
    Font,
    /// Nothing is stored, not even the code.
    Omitted,
    /// The scale mode with the drawing state that travels with it.
    ScaleMode,
    List,
    ItemData,
    PropertyPages,
    /// What a control that is not built in saves of itself.
    ControlState,
    /// The data bindings of a control that is not built in.
    Bindings,
    /// A kind of value that cannot be written yet.
    Unported(&'static str),
}

/// A default value.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DefaultValue {
    Number(i32),
    Bool(bool),
    /// The bit pattern of a single-precision number.
    Bits(u32),
    Str(&'static str),
    NoPicture,
}
