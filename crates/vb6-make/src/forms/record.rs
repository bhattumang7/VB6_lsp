//! The record of one control: header, name, type and properties.

use vb6_formats::frm::{BeginBlock, PropKind, PropValue};
use vb6_formats::frx::{self, records::StdFontRecord};

use super::class::{Class, DefaultValue, Kind, Limit, Property, Syntax};
use super::scale::{Axis, ClientArea, Environment, ExternalControl, Scale};
use super::value::{self, Files, Value};
use super::{format, syntax, window, FormError};

/// The byte that ends the properties of a record.
const END_OF_PROPERTIES: u8 = 0xFF;

/// Where a control sits and what it inherits.
#[derive(Clone, Copy)]
pub struct Context<'a> {
    pub environment: &'a Environment,
    pub companions: Files<'a>,
    /// The font of the root object, which every new control starts with a copy of.
    pub form_font: &'a StdFontRecord,
    /// Whether the file is of a version whose controls start with another font.
    pub old_format: bool,
    /// The coordinate system of the container.
    pub container: Scale,
    /// Whether the control is a menu with menus below it.
    pub has_submenu: bool,
    /// The moves of a control read inside one that holds none.
    pub moved: Option<&'a window::Moved>,
    /// The window the form gives an aligned control: left, top, width, height in pixels.
    pub aligned: Option<[i32; 4]>,
    /// The place in the tab order, for the classes that have one.
    pub tab_index: Option<i16>,
    /// What a control that is not built in says about itself.
    pub external: Option<&'a ExternalControl>,
}

impl Context<'_> {
    /// Whether the control is given this property by its container. A built-in class
    /// has all of those it knows.
    fn has(&self, property: &str) -> bool {
        self.external.is_none_or(|e| e.has(property))
    }
}

/// Append the record of `block`.
pub fn write(
    out: &mut Vec<u8>,
    class: &Class,
    id: u8,
    name: &str,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    check_properties(class, block, context)?;
    check_refusals(class, block, context)?;
    let index = match value::find(block, "Index", context.companions) {
        Some(v) if !class.is_form() => Some(v.short()?).filter(|&i| i != -1),
        _ => None,
    };

    let start = out.len();
    out.extend_from_slice(&[0; 4]);
    out.push(id);
    if let Some(index) = index {
        out.extend_from_slice(&index.to_le_bytes());
    }
    string(
        out,
        &value::ansi(name, context.environment.code_page)?,
    )?;
    out.push(class.type_code);
    if let Some(external) = context.external {
        string(
            out,
            &value::ansi(&external.class_name, context.environment.code_page)?,
        )?;
    }
    for property in class.properties.iter().filter(|p| context.has(p.name)) {
        write_property(out, class, property, block, context)?;
    }
    out.push(END_OF_PROPERTIES);

    let mut length = (out.len() - start) as u32;
    if index.is_some() {
        length |= 0x8000_0000;
    }
    out[start..start + 4].copy_from_slice(&length.to_le_bytes());
    Ok(())
}

/// Reject lines that cannot be stored.
fn check_properties(
    class: &Class,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    for property in &block.properties {
        // Everything else in the section of a control that is not built in is its own.
        // A data format block is stored like any other; a data bindings block is the
        // control's too.
        if context.external.is_some() {
            continue;
        }
        if property.name.starts_with("Attribute.") {
            continue;
        }
        if !class.knows(&property.name) {
            return Err(FormError::UnknownProperty {
                control: block.name.clone(),
                property: property.name.clone(),
            });
        }
        if let PropKind::BeginProperty { .. } = property.kind {
            let data_format = property.name.eq_ignore_ascii_case("DataFormat")
                && class.syntax(&property.name) == Some(Syntax::Other);
            // A picture is taken only as a value: VB6 cannot load one given as a block.
            if !property.name.eq_ignore_ascii_case("Font") && !data_format {
                return Err(FormError::BlockForValue {
                    control: block.name.clone(),
                    property: property.name.clone(),
                });
            }
        }
    }
    Ok(())
}

/// Reject the values the control refuses to take.
fn check_refusals(
    class: &Class,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    // Every line is read, also one that a later line replaces.
    for property in &block.properties {
        let PropValue::Scalar(text) = &property.value else {
            continue;
        };
        // A shortcut is spelled in a form of its own; a companion file holds what
        // it holds.
        if property.name.eq_ignore_ascii_case("Shortcut")
            || property.name.starts_with("Attribute.")
            || frx::parse_frx_reference(text).is_some()
        {
            continue;
        }
        if !reads_line(context, &property.name) {
            continue;
        }
        let syntax = class.syntax(&property.name).unwrap_or(Syntax::Ignored);
        if !syntax::reads(syntax, text) {
            let line = std::slice::from_ref(property);
            let v = value::find_in(&block.name, line, &property.name, context.companions);
            return Err(v.expect("a plain line").refused());
        }
    }
    for property in &block.properties {
        let Some(v) = value::find(block, &property.name, context.companions) else {
            continue;
        };
        if !reads_line(context, &property.name) {
            continue;
        }
        let refused = match class.limit(&property.name) {
            // The number is read as 16 unsigned bits, so that a negative one is too large.
            Some(Limit::Value(maximum)) => v.integer()? as u16 > u16::from(maximum),
            Some(Limit::Length(maximum)) => v.string()?.len() > usize::from(maximum),
            None => match property.name.to_ascii_lowercase().as_str() {
                "backcolor" | "bordercolor" | "fillcolor" | "forecolor" | "maskcolor" => {
                    !is_color(v.integer()? as u32)
                }
                // The sixteen ways a pen combines with what is under it.
                "drawmode" => !(1..=16).contains(&(v.integer()? as u16)),
                "drawwidth" => v.short()? < 1,
                "borderwidth" if class.name == "Shape" => !(1..=8192).contains(&v.short()?),
                "borderwidth" if class.name == "Line" => v.short()? < 1,
                "dragicon" | "mouseicon" => !is_icon(&v)?,
                "icon" if is_top_window(class) || class.name == "UserDocument" => !is_icon(&v)?,
                "linktopic" if is_top_window(class) => v.string()?.len() > 255,
                "linktopic" => !is_link_topic(&v.string()?),
                "linkitem" => v.string()?.len() >= 255,
                "mousepointer" => {
                    let pointer = v.integer()? as u16;
                    pointer > 15 && pointer != 99
                }
                "width" => context
                    .container
                    .size(Axis::Horizontal, v.single()?)
                    .is_none(),
                "height" => context
                    .container
                    .size(Axis::Vertical, v.single()?)
                    .is_none(),
                // An array element is numbered from zero; -1 is no element.
                "index" => v.short()? < -1,
                "passwordchar" if class.name == "TextBox" => is_password_refused(block, &v)?,
                "maxlength" if class.name == "TextBox" => u16::try_from(v.integer()?).is_err(),
                "interval" if class.name == "Timer" => u16::try_from(v.integer()?).is_err(),
                "columns" if class.name == "ListBox" => v.short()? < 0,
                "scalewidth" if class.own_scale => {
                    is_scale_refused(class, block, context, Axis::Horizontal, v.single()?)?
                }
                "scaleheight" if class.own_scale => {
                    is_scale_refused(class, block, context, Axis::Vertical, v.single()?)?
                }
                "hscrollsmallchange" | "vscrollsmallchange" if class.name == "UserDocument" => {
                    let axis = if property.name.starts_with(['H', 'h']) {
                        Axis::Horizontal
                    } else {
                        Axis::Vertical
                    };
                    let own = own_scale(block, context.environment, context.companions)?;
                    // A step of less than twelve twips is refused.
                    own.coordinate(axis, v.single()?) < 12
                }
                "smallchange" | "largechange" if is_scroll_bar(class) => v.short()? < 1,
                _ => false,
            },
        };
        if refused {
            return Err(v.refused());
        }
    }
    if is_scroll_bar(class) {
        check_scroll_value(block, context)?;
    }
    // A control can only be linked once it says what to.
    if !is_top_window(class) {
        let line = |name| value::find(block, name, context.companions);
        if let Some(mode) = line("LinkMode").filter(|_| reads_line(context, "LinkMode")) {
            let topic = line("LinkTopic").map(|v| v.string()).transpose()?;
            if mode.integer()? != 0 && topic.is_none_or(|t| t.is_empty()) {
                return Err(mode.refused());
            }
        }
    }
    Ok(())
}

fn is_top_window(class: &Class) -> bool {
    matches!(class.name, "Form" | "MDIForm")
}

/// A password is hidden behind one printable character or blank, or not at all.
fn is_password_refused(block: &BeginBlock, value: &Value<'_>) -> Result<bool, FormError> {
    let text = value.string()?;
    // The length is counted in 16 bits, up to the first NUL.
    Ok(match password_length(&text) as u16 {
        0 => false,
        1 => {
            !is_printable(text[0]).ok_or_else(|| FormError::NeedsWindows {
                control: block.name.clone(),
                property: "PasswordChar".into(),
            })?
        }
        _ => true,
    })
}

fn password_length(text: &[u8]) -> usize {
    text.iter().position(|&c| c == 0).unwrap_or(text.len())
}

/// Whether the system, in the user's locale, counts a character as a letter of either
/// case, a digit, white space, punctuation or a blank. A character it cannot classify
/// passes.
#[cfg(windows)]
fn is_printable(character: u8) -> Option<bool> {
    #[link(name = "kernel32")]
    extern "system" {
        fn GetUserDefaultLCID() -> u32;
        fn GetStringTypeExA(
            locale: u32,
            info_type: u32,
            text: *const u8,
            length: i32,
            character_types: *mut u16,
        ) -> i32;
    }
    const CHARACTER_CLASSES: u32 = 1;
    const UPPER_LOWER_DIGIT_SPACE_PUNCTUATION_BLANK: u16 = 0x5F;
    let mut types = 1u16;
    // SAFETY: one byte of text is read and one word of classes is written.
    unsafe {
        GetStringTypeExA(
            GetUserDefaultLCID(),
            CHARACTER_CLASSES,
            &character,
            1,
            &mut types,
        );
    }
    Some(types & UPPER_LOWER_DIGIT_SPACE_PUNCTUATION_BLANK != 0)
}

#[cfg(not(windows))]
fn is_printable(_character: u8) -> Option<bool> {
    None
}

/// A unit of the designer's own scale is the client area divided by `units`; one too
/// close to zero, or dividing by zero, is refused.
fn is_scale_refused(
    class: &Class,
    block: &BeginBlock,
    context: &Context<'_>,
    axis: Axis,
    units: f32,
) -> Result<bool, FormError> {
    if units == 0.0 {
        return Ok(true);
    }
    let environment = context.environment;
    if let Some(area) = client_area(block, environment, context.companions)? {
        let factor = unit_factor(area, environment, axis, units);
        return Ok(factor.abs() < SMALLEST_FACTOR);
    }
    // Without the window's client area the unit is accepted only if the smallest area
    // the lines allow is not empty and large enough for it.
    let pixels = least_client_pixels(class, block, context, axis)?;
    let per_pixel = match axis {
        Axis::Horizontal => environment.twips_per_pixel_x,
        Axis::Vertical => environment.twips_per_pixel_y,
    };
    let twips = pixels.saturating_mul(per_pixel) as f32;
    let factor = (f64::from(twips) / f64::from(units)) as f32;
    if pixels < 1 || factor.abs() < SMALLEST_FACTOR {
        return Err(FormError::MissingClientArea {
            control: block.name.clone(),
        });
    }
    Ok(false)
}

/// The fewest pixels the client area of the window of `block` can have along `axis`,
/// by its lines; zero where they do not tell.
fn least_client_pixels(
    class: &Class,
    block: &BeginBlock,
    context: &Context<'_>,
    axis: Axis,
) -> Result<i32, FormError> {
    let environment = context.environment;
    let (from, size, per_pixel, border) = match axis {
        Axis::Horizontal => (
            "Left",
            "Width",
            environment.twips_per_pixel_x,
            environment.window_border.0,
        ),
        Axis::Vertical => (
            "Top",
            "Height",
            environment.twips_per_pixel_y,
            environment.window_border.1,
        ),
    };
    let twips = |name: &str| -> Result<Option<i32>, FormError> {
        Ok(value::find(block, name, context.companions)
            .map(|v| v.single())
            .transpose()?
            .map(|n| context.container.length(axis, n)))
    };
    if !class.is_form() {
        let size = match twips(size)? {
            Some(size) => size,
            None => default_extent(class, size, environment),
        };
        // A raised border takes two thin borders from each side.
        return Ok(window::pixels(size, per_pixel).saturating_sub(4 * border));
    }
    // A designer that does not give its client area takes that of a window the lines
    // say nothing about.
    let whole = |from: &str, size: &str, per_pixel| -> Result<i32, FormError> {
        let from = twips(from)?.unwrap_or(0);
        let size = twips(size)?.unwrap_or(0);
        Ok((window::pixels(from.wrapping_add(size), per_pixel) - window::pixels(from, per_pixel))
            .min(window::pixels(size, per_pixel)))
    };
    let own = whole(&format!("Client{from}"), &format!("Client{size}"), per_pixel)?;
    let (other_from, other_size, other_pixel) = match axis {
        Axis::Horizontal => ("ClientTop", "ClientHeight", environment.twips_per_pixel_y),
        Axis::Vertical => ("ClientLeft", "ClientWidth", environment.twips_per_pixel_x),
    };
    // A rectangle without area along either axis is replaced as a whole.
    if whole(other_from, other_size, other_pixel)? < 1 {
        return Ok(0);
    }
    Ok(own)
}

/// The smallest number of twips a unit of a designer's own scale may stand for.
const SMALLEST_FACTOR: f32 = 1e-6;

/// Whether a picture can serve as an icon or cursor: an icon, a cursor or nothing.
fn is_icon(value: &Value<'_>) -> Result<bool, FormError> {
    Ok(value.picture_data()?.is_none_or(|data| {
        data.is_empty() || data.starts_with(&[0, 0, 1, 0]) || data.starts_with(&[0, 0, 2, 0])
    }))
}

/// Whether a text is empty or names an application and a topic, as `app|topic`.
fn is_link_topic(text: &[u8]) -> bool {
    text.is_empty()
        || text.len() < 256
            && text
                .iter()
                .position(|&b| b == b'|')
                .is_some_and(|at| at > 0 && at + 1 < text.len())
}

/// Whether a number is a colour: red, green and blue, an entry of the default
/// palette, a colour matched to the palette, or one of the system's colours.
fn is_color(color: u32) -> bool {
    match color >> 24 {
        0x00 | 0x02 => true,
        0x01 => color & 0x00FF_0000 == 0,
        0x80 => color & 0xFFFF <= 24,
        _ => false,
    }
}

fn is_scroll_bar(class: &Class) -> bool {
    matches!(class.name, "HScrollBar" | "VScrollBar")
}

/// A scroll bar's value lies between its ends, whichever of them is the larger. It is
/// set after them, also when the designer section gives none.
fn check_scroll_value(block: &BeginBlock, context: &Context<'_>) -> Result<(), FormError> {
    let line = |name| value::find(block, name, context.companions);
    let (min, max, value) = (line("Min"), line("Max"), line("Value"));
    let number = |v: &Option<Value<'_>>, unset| v.as_ref().map_or(Ok(unset), Value::short);
    let low = number(&min, 0)?;
    let high = number(&max, i16::MAX)?;
    let at = number(&value, 0)?;
    if (low.min(high)..=low.max(high)).contains(&at) {
        return Ok(());
    }
    // Without a `Value` line it is the end that leaves zero out which cannot be met.
    let culprit = value.or(if (low > 0) == (low < high) { min } else { max });
    Err(culprit.expect("zero is within the ends of a new bar").refused())
}

/// Whether a line of this name sets a property of the object.
fn reads_line(context: &Context<'_>, name: &str) -> bool {
    context.has(name)
        || context.external.is_some_and(|e| {
            // The place of an invisible control, and the size of a placed one.
            (name.eq_ignore_ascii_case("Left") && e.has("IconLeft"))
                || (name.eq_ignore_ascii_case("Top") && e.has("IconTop"))
                || (["Top", "Width", "Height"]
                    .iter()
                    .any(|p| name.eq_ignore_ascii_case(p))
                    && e.has("Left"))
        })
}

/// A counted, NUL-terminated string.
fn string(out: &mut Vec<u8>, bytes: &[u8]) -> Result<(), FormError> {
    let length = u16::try_from(bytes.len()).map_err(|_| FormError::TooLong)?;
    out.extend_from_slice(&length.to_le_bytes());
    out.extend_from_slice(bytes);
    out.push(0);
    Ok(())
}

fn write_property(
    out: &mut Vec<u8>,
    class: &Class,
    property: &Property,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    let companions = context.companions;
    let code = property.code;
    // The place of an invisible control is given by the same lines as any other.
    let line_name = match property.name {
        "IconLeft" => "Left",
        "IconTop" => "Top",
        name => name,
    };
    let line = value::find(block, line_name, companions);
    // A list box of check boxes selects one entry at a time.
    if class.name == "ListBox"
        && property.name == "MultiSelect"
        && value::find(block, "Style", companions)
            .map(|v| v.integer())
            .transpose()?
            == Some(1)
    {
        return Ok(());
    }
    let missing = || -> ! {
        unimplemented!(
            "the value a new {} has for {} when {} does not set it",
            class.name,
            property.name,
            block.name
        )
    };

    match property.kind {
        _ if property.name == "TabIndex" => {
            if let Some(index) = context.tab_index {
                out.push(code);
                out.extend_from_slice(&index.to_le_bytes());
            }
        }
        Kind::Omitted => {}
        Kind::Bindings => write_bindings(out, code, block, context)?,
        Kind::ControlState => {
            let external = context.external.expect("only external controls");
            write_state(out, code, block, external)?;
        }
        Kind::Font => write_font(out, code, block, context)?,
        Kind::ScaleMode => write_scale_mode(out, code, block, context)?,
        Kind::Position => write_position(out, class, code, block, context)?,
        Kind::ClientRect => {
            out.push(code);
            for twips in client_rectangle(block, context)? {
                out.extend_from_slice(&twips.to_le_bytes());
            }
        }
        Kind::List | Kind::ItemData => write_items(out, property, block, context)?,
        Kind::PropertyPages => {
            if let Some(v) = line {
                let pages = v.property_pages()?;
                out.push(code);
                out.extend_from_slice(&(pages.len() as u32).to_le_bytes());
                for page in pages {
                    let length = u16::try_from(page.len() + 1).map_err(|_| FormError::TooLong)?;
                    out.extend_from_slice(&length.to_le_bytes());
                    out.extend_from_slice(&page);
                    out.push(0);
                }
            }
        }
        Kind::Str | Kind::Text => match (line, property.default) {
            (Some(v), default) => {
                let mut bytes = v.string()?;
                // A password character is one byte.
                if property.name == "PasswordChar" {
                    bytes.truncate(password_length(&bytes).min(1));
                }
                if !matches!(default, Some(DefaultValue::Str(d)) if d.as_bytes() == bytes) {
                    out.push(code);
                    string(out, &bytes)?;
                }
            }
            (None, Some(_)) => {}
            // A menu that is given no caption has an empty one.
            (None, None) if class.name == "Menu" => {
                out.push(code);
                string(out, b"")?;
            }
            (None, None) => missing(),
        },
        Kind::ComboText => {
            if let Some(v) = line {
                let bytes = v.string()?;
                if !bytes.is_empty() {
                    out.push(code);
                    let style = value::find(block, "Style", companions);
                    let drop_down_list = style.map(|s| s.integer()).transpose()? == Some(2);
                    if !drop_down_list {
                        string(out, &bytes)?;
                    }
                }
            }
        }
        Kind::Wide => match line {
            Some(v) => {
                let units: Vec<u16> = v.characters()?.encode_utf16().collect();
                let is_default = matches!(property.default, Some(DefaultValue::Str(d)) if d.encode_utf16().eq(units.iter().copied()));
                if !is_default {
                    out.push(code);
                    let count = u16::try_from(units.len()).map_err(|_| FormError::TooLong)?;
                    out.extend_from_slice(&count.to_le_bytes());
                    out.extend(units.iter().flat_map(|u| u.to_le_bytes()));
                }
            }
            None if property.default.is_some() => {}
            // A new data control names no database, table or connection.
            None if class.name == "Data" => {
                out.push(code);
                out.extend_from_slice(&0u16.to_le_bytes());
            }
            None => missing(),
        },
        Kind::Picture => {
            if let Some(record) = line.map(|v| v.picture()).transpose()?.flatten() {
                out.push(code);
                out.extend_from_slice(&record);
            }
        }
        Kind::Bool if property.name == "_submenu" => {
            if context.has_submenu {
                out.extend_from_slice(&[code, 0xFF]);
            }
        }
        // Set by the menu editor only, never by a designer line.
        Kind::Bool if property.name == "_separator" => {}
        // Objects are bound through a property block, which is rejected before this.
        Kind::Unported(_) if property.name == "DataFormat" => {
            // Each block makes a new object; the last one stays on the control.
            let members = block.properties.iter().rev().find_map(|p| match &p.value {
                PropValue::Bag(members) if p.name.eq_ignore_ascii_case("DataFormat") => {
                    Some(members)
                }
                _ => None,
            });
            if let Some(members) = members {
                if let Some(object) = format::save(
                    &block.name,
                    class.name,
                    members,
                    companions,
                    context.environment,
                )? {
                    out.push(code);
                    out.extend_from_slice(&object);
                }
            }
        }
        Kind::Unported(_) if property.name == "DataSource" => {}
        // Without a saved object the container stores the property with nothing after it.
        Kind::Unported(_) if property.name == "OleObjectBlob" && line.is_none() => out.push(code),
        Kind::Unported(what) => unimplemented!("store {what} of {}", block.name),
        // A line that was moved starts on a whole pixel, and its ends keep their places
        // relative to its corner.
        Kind::X | Kind::Y if class.name == "Line" && context.moved.is_some() => {
            let ends = line_ends(block, context)?;
            let at = origin(class, block, context)?;
            let (end, side, per_pixel) = match property.name {
                "X1" => (ends[0][0], 0, context.environment.twips_per_pixel_x),
                "Y1" => (ends[0][1], 1, context.environment.twips_per_pixel_y),
                "X2" => (ends[1][0], 0, context.environment.twips_per_pixel_x),
                _ => (ends[1][1], 1, context.environment.twips_per_pixel_y),
            };
            let corner = ends[0][side].min(ends[1][side]);
            let twips = at[side]
                .wrapping_mul(per_pixel)
                .wrapping_add(end.wrapping_sub(corner));
            out.push(code);
            out.extend_from_slice(&twips.to_le_bytes());
        }
        Kind::Int
        | Kind::Long
        | Kind::Bool
        | Kind::Byte
        | Kind::Single
        | Kind::X
        | Kind::Y
        | Kind::Width
        | Kind::Height => match line {
            // Without the support the value is read and dropped.
            Some(v)
                if property.name == "RightToLeft" && !context.environment.right_to_left =>
            {
                v.boolean()?;
            }
            Some(v) => match (context.moved, property.name) {
                (Some(_), "Left" | "Top" | "IconLeft" | "IconTop") => {
                    let (side, per_pixel) = if line_name == "Left" {
                        (0, context.environment.twips_per_pixel_x)
                    } else {
                        (1, context.environment.twips_per_pixel_y)
                    };
                    // `origin` includes the distance moved.
                    let at = origin(class, block, context)?;
                    out.push(code);
                    out.extend_from_slice(&at[side].wrapping_mul(per_pixel).to_le_bytes());
                }
                _ => write_number(out, property, v, context.container)?,
            },
            None if property.default.is_some() => {}
            None if matches!(line_name, "Left" | "Top") => {
                let at = if line_name == "Left" {
                    moved_from_origin(class, context, 0)
                        .wrapping_mul(context.environment.twips_per_pixel_x)
                } else {
                    moved_from_origin(class, context, 1)
                        .wrapping_mul(context.environment.twips_per_pixel_y)
                };
                out.push(code);
                out.extend_from_slice(&at.to_le_bytes());
            }
            None => match initial_value(class, property.name) {
                Some(bytes) => {
                    out.push(code);
                    out.extend_from_slice(bytes);
                }
                None => missing(),
            },
        },
    }
    Ok(())
}

/// The block a control saves itself into: its tag, the interfaces it offers, the length
/// and what it writes.
fn write_state(
    out: &mut Vec<u8>,
    code: u8,
    block: &BeginBlock,
    external: &ExternalControl,
) -> Result<(), FormError> {
    let offered = external.persistence;
    let interfaces = u16::from(offered.stream_init)
        | u16::from(offered.stream) << 2
        | u16::from(offered.property_bag) << 3;
    if interfaces == 0 {
        return Err(FormError::NotPersistable {
            control: block.name.clone(),
        });
    }
    let length = u32::try_from(external.state.len()).map_err(|_| FormError::TooLong)?;
    out.push(code);
    out.extend_from_slice(b"LB");
    out.extend_from_slice(&interfaces.to_le_bytes());
    out.extend_from_slice(&length.to_le_bytes());
    out.extend_from_slice(&external.state);
    Ok(())
}

/// The bindings of a control: the marker, the counts of the three kinds of bound
/// property and the data member. Bound properties are declared by a `DataBindings`
/// block; without one there is only the member, and without a member line nothing.
fn write_bindings(
    out: &mut Vec<u8>,
    code: u8,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    if !context.has("DataMember") {
        return Ok(());
    }
    let Some(member) = value::find(block, "DataMember", context.companions) else {
        return Ok(());
    };
    out.push(code);
    for word in [0xFAC6u16, 0, 0, 0, 1] {
        out.extend_from_slice(&word.to_le_bytes());
    }
    string(out, &member.string()?)
}

/// Left, top, width and height of a form's client area, in twips. A number the
/// designer section leaves out is zero. A rectangle that is then less than a pixel wide
/// or high is replaced, all of it, by what the window the form gets reports.
fn client_rectangle(block: &BeginBlock, context: &Context<'_>) -> Result<[i32; 4], FormError> {
    let number = |name, axis| -> Result<i32, FormError> {
        Ok(value::find(block, name, context.companions)
            .map(|v| v.single())
            .transpose()?
            .map_or(0, |n| context.container.length(axis, n)))
    };
    let twips = [
        number("ClientLeft", Axis::Horizontal)?,
        number("ClientTop", Axis::Vertical)?,
        number("ClientWidth", Axis::Horizontal)?,
        number("ClientHeight", Axis::Vertical)?,
    ];
    let x = context.environment.twips_per_pixel_x;
    let y = context.environment.twips_per_pixel_y;
    let [left, top, width, height] = twips;
    let has_area = |from: i32, size: i32, per_pixel| {
        window::pixels(from.wrapping_add(size), per_pixel) > window::pixels(from, per_pixel)
    };
    if has_area(left, width, x) && has_area(top, height, y) {
        return Ok(twips);
    }
    // Only now do the `Left`, `Top`, `Width` and `Height` lines matter: they place the
    // window whose client area is stored.
    let window = context
        .environment
        .form_windows
        .iter()
        .find(|w| w.control.eq_ignore_ascii_case(&block.name))
        .ok_or_else(|| FormError::MissingClientArea {
            control: block.name.clone(),
        })?;
    Ok([
        window.left * x,
        window.top * y,
        window.width * x,
        window.height * y,
    ])
}

/// The stored form of the number a new control has, for those always stored.
fn initial_value(class: &Class, name: &str) -> Option<&'static [u8]> {
    Some(match (class.name, name) {
        // Both ends of a new line are at the origin.
        ("Line", "X1" | "Y1" | "X2" | "Y2") => &[0, 0, 0, 0],
        ("Data", "Exclusive" | "ReadOnly") => &[0],
        ("Data", "Options") => &[0, 0],
        // A dynaset, of the Jet engine, with the driver's choice of cursor.
        ("Data", "RecordsetType") => &[1],
        ("Data", "DefaultType") => &[2],
        ("Data", "DefaultCursorType") => &[0],
        _ => return None,
    })
}

fn write_number(
    out: &mut Vec<u8>,
    property: &Property,
    v: Value<'_>,
    container: Scale,
) -> Result<(), FormError> {
    let mut bytes = Vec::with_capacity(4);
    let number = match property.kind {
        Kind::Int => {
            let n = if property.name == "Shortcut" {
                v.shortcut()?
            } else {
                v.short()?
            };
            bytes.extend_from_slice(&n.to_le_bytes());
            DefaultValue::Number(n.into())
        }
        Kind::Long => {
            let n = v.integer()?;
            bytes.extend_from_slice(&n.to_le_bytes());
            DefaultValue::Number(n)
        }
        Kind::Bool => {
            let b = v.boolean()?;
            bytes.push(if b { 0xFF } else { 0 });
            DefaultValue::Bool(b)
        }
        Kind::Byte => {
            let n = v.integer()?;
            bytes.push(u8::try_from(n).map_err(|_| v.bad())?);
            DefaultValue::Number(n)
        }
        Kind::Single => {
            let n = v.single()?;
            bytes.extend_from_slice(&n.to_le_bytes());
            DefaultValue::Bits(n.to_bits())
        }
        _ => {
            let n = v.single()?;
            // A timer's place is a placement line; a line's end points are in the
            // container's units.
            let twips = match (property.name, property.kind) {
                ("Left", _) => container.position(Axis::Horizontal, n),
                ("Top", _) => container.position(Axis::Vertical, n),
                (_, Kind::X) => container.coordinate(Axis::Horizontal, n),
                (_, Kind::Y) => container.coordinate(Axis::Vertical, n),
                (_, Kind::Width) => container.length(Axis::Horizontal, n),
                _ => container.length(Axis::Vertical, n),
            };
            bytes.extend_from_slice(&twips.to_le_bytes());
            DefaultValue::Number(twips)
        }
    };
    if property.default != Some(number) {
        out.push(property.code);
        out.extend_from_slice(&bytes);
    }
    Ok(())
}

/// Left, top, width and height of a control's window as loaded, in twips.
pub fn place(
    class: &Class,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<[i32; 4], FormError> {
    let container = context.container;
    let line = |name| {
        value::find(block, name, context.companions)
            .map(|v| v.single())
            .transpose()
    };
    let size = |name, axis| -> Result<i32, FormError> {
        Ok(match value::find(block, name, context.companions) {
            Some(v) => container
                .size(axis, v.single()?)
                .ok_or_else(|| v.refused())?,
            // Only the control knows its own size.
            None if context.external.is_some() => {
                return Err(FormError::MissingProperty {
                    control: block.name.clone(),
                    property: name.to_string(),
                });
            }
            None => default_extent(class, name, context.environment),
        })
    };
    // A control starts at the origin.
    let position = |name, axis| -> Result<i32, FormError> {
        Ok(line(name)?.map_or(0, |n| container.position(axis, n)))
    };
    let mut twips = [
        position("Left", Axis::Horizontal)?,
        position("Top", Axis::Vertical)?,
        size("Width", Axis::Horizontal)?,
        size("Height", Axis::Vertical)?,
    ];
    if let Some(by) = context.moved {
        move_loaded(&mut twips, by, class, context);
    }
    window::settle(&mut twips, class, block, context)?;
    window::fit_picture(&mut twips, class, block, context)?;
    Ok(twips)
}

/// The numbers of a control that was moved while its form loaded.
fn move_loaded(twips: &mut [i32; 4], by: &window::Moved, class: &Class, context: &Context<'_>) {
    let windowed = windowed(class, context);
    let stopped = window::move_control(twips, by, windowed, context.environment) && windowed;
    // The window of a list or combo box takes a height of its own.
    if stopped
        && matches!(
            class.name,
            "ComboBox" | "ListBox" | "DriveListBox" | "DirListBox" | "FileListBox"
        )
    {
        unimplemented!("the height of a list or combo box window that a move stops short");
    }
}

/// Whether moving the control moves a window made for it here: an external control
/// places its own, whether or not it has one.
fn windowed(class: &Class, context: &Context<'_>) -> bool {
    context.external.is_none() && !class.is_windowless()
}

/// The two ends of a line, in twips; an end that is not given is at the origin.
fn line_ends(block: &BeginBlock, context: &Context<'_>) -> Result<[[i32; 2]; 2], FormError> {
    let end = |name, axis| -> Result<i32, FormError> {
        Ok(value::find(block, name, context.companions)
            .map(|v| v.single())
            .transpose()?
            .map_or(0, |n| context.container.coordinate(axis, n)))
    };
    Ok([
        [end("X1", Axis::Horizontal)?, end("Y1", Axis::Vertical)?],
        [end("X2", Axis::Horizontal)?, end("Y2", Axis::Vertical)?],
    ])
}

/// Where a control is, in pixels of its container's window.
pub fn origin(
    class: &Class,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<[i32; 2], FormError> {
    let sides = [
        ("Left", Axis::Horizontal, context.environment.twips_per_pixel_x),
        ("Top", Axis::Vertical, context.environment.twips_per_pixel_y),
    ];
    // A line is placed by the upper left corner of its ends.
    let ends = (class.name == "Line")
        .then(|| line_ends(block, context))
        .transpose()?;
    let mut at = [0; 2];
    for (i, (name, axis, per_pixel)) in sides.into_iter().enumerate() {
        let line = value::find(block, name, context.companions);
        let twips = match ends {
            Some(ends) => ends[0][i].min(ends[1][i]),
            None => line.map(|v| v.single()).transpose()?.map_or(0, |n| {
                // A timer keeps its place as it keeps the other numbers of its icon.
                if class.name == "Timer" {
                    context.container.coordinate(axis, n)
                } else {
                    context.container.position(axis, n)
                }
            }),
        };
        let mut pixel = window::pixels(twips, per_pixel);
        if windowed(class, context) {
            pixel = window::within_reach(pixel);
        }
        at[i] = context
            .moved
            .map_or(pixel, |m| m.apply(i, pixel, windowed(class, context)));
    }
    Ok(at)
}

/// Where a control that was at the origin is along `side` after its moves.
fn moved_from_origin(class: &Class, context: &Context<'_>, side: usize) -> i32 {
    context
        .moved
        .map_or(0, |m| m.apply(side, 0, windowed(class, context)))
}

fn write_position(
    out: &mut Vec<u8>,
    class: &Class,
    code: u8,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    let mut twips = place(class, block, context)?;
    if let Some(window) = context.aligned {
        window::follow(&mut twips, window, context.environment);
    }
    out.push(code);
    if twips.iter().all(|&t| -0x8000 < t && t < 0x8000) {
        out.extend(twips.iter().flat_map(|&t| (t as i16).to_le_bytes()));
    } else {
        // The marker says four longs follow.
        out.extend_from_slice(&i16::MIN.to_le_bytes());
        out.extend(twips.iter().flat_map(|t| t.to_le_bytes()));
    }
    Ok(())
}

/// The width or height in twips of a new control whose designer section gives none.
fn default_extent(class: &Class, name: &str, environment: &Environment) -> i32 {
    let bars = &environment.scroll_bars;
    let (width, height) = match class.name {
        "HScrollBar" => (bars.horizontal_arrow_width * 5, bars.horizontal_height),
        "VScrollBar" => (bars.vertical_width, bars.vertical_arrow_height * 5),
        "ComboBox" => (80, 21),
        "Data" => (76, 16),
        "OLE" => (200, 75),
        _ => (80, 32),
    };
    if name == "Width" {
        width * environment.twips_per_pixel_x
    } else {
        height * environment.twips_per_pixel_y
    }
}

/// The longest font name, in bytes, that a `FontName` line may give.
const LONGEST_FONT_NAME: usize = 31;
/// The largest size in points that a `FontSize` line may give.
const LARGEST_FONT_SIZE: f32 = 2160.0;

/// The font an object ends up with: `start`, changed by the separate font lines, then
/// replaced by its `Font` block if it has one.
pub fn font_of(
    block: &BeginBlock,
    start: &StdFontRecord,
    environment: &Environment,
    companions: Files<'_>,
) -> Result<StdFontRecord, FormError> {
    let line = |name| value::find(block, name, companions);
    let mut font = start.clone();
    if let Some(v) = line("FontName") {
        let name = v.string()?;
        if name.len() > LONGEST_FONT_NAME {
            return Err(v.refused());
        }
        // A face that is not installed has no character set of its own.
        font.charset = (environment.face_charset)(&name).map_or(u16::MAX, u16::from);
        font.name = name;
    }
    if let Some(v) = line("FontSize") {
        let points = v.single()?;
        if !(0.0..=LARGEST_FONT_SIZE).contains(&points) {
            return Err(v.refused());
        }
        // The font is given whole ten-thousandths of a point, and takes no size of zero.
        let size = (f64::from(points) * 10000.0) as u32;
        if !value::takes_size(u64::from(size), u64::from(environment.pixels_per_inch_y)) {
            return Err(v.refused());
        }
        font.size_times_10k = size;
    }
    if let Some(v) = line("FontBold") {
        font.weight = if v.boolean()? { 700 } else { 400 };
    }
    for (name, bit) in [
        ("FontItalic", 0x02),
        ("FontStrikethru", 0x08),
        ("FontUnderline", 0x04),
    ] {
        if let Some(v) = line(name) {
            if v.boolean()? {
                font.flags |= bit;
            } else {
                font.flags &= !bit;
            }
        }
    }
    // Every block is read; the last one is put into the font.
    let mut last = None;
    for property in &block.properties {
        if let PropValue::Bag(members) = &property.value {
            if property.name.eq_ignore_ascii_case("Font") {
                value::check_members(&block.name, members, companions)?;
                last = Some(members);
            }
        }
    }
    if let Some(members) = last {
        let dpi = u64::from(environment.pixels_per_inch_y);
        font = value::font(&block.name, members, &font, dpi, companions)?;
    }
    Ok(font)
}

fn write_font(
    out: &mut Vec<u8>,
    code: u8,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    let is_root = Class::by_designer_type(&block.control_type).is_some_and(Class::is_form);
    // Stored only when it differs: a form's from the default, a control's from its form's.
    let reference = if is_root {
        &context.environment.default_font
    } else {
        context.form_font
    };
    // In a file of version 1 or 2 the form and each control start with a font of
    // their own; otherwise with what they are compared to.
    let start = if context.old_format {
        &context.environment.old_default_font
    } else {
        reference
    };
    let font = font_of(block, start, context.environment, context.companions)?;
    if font != *reference {
        out.push(code);
        font.write(out);
    }
    Ok(())
}

fn write_scale_mode(
    out: &mut Vec<u8>,
    code: u8,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    let line = |name| value::find(block, name, context.companions);
    let mode = match line("ScaleMode") {
        Some(v) => {
            let mode = v.short()?;
            if mode != 0 && Scale::of_mode(mode.into(), context.environment).is_none() {
                return Err(v.refused());
            }
            mode
        }
        None => 1,
    };
    // Read in every mode: a line that is no number is an error.
    for name in ["ScaleLeft", "ScaleTop", "ScaleWidth", "ScaleHeight"] {
        if let Some(v) = line(name) {
            v.single()?;
        }
    }
    let auto_redraw = line("AutoRedraw")
        .map(|v| v.boolean())
        .transpose()?
        .unwrap_or(false);
    let transparent = line("FontTransparent")
        .map(|v| v.boolean())
        .transpose()?
        .unwrap_or(true);
    // Bit 0: the unit is a fractional factor. Bit 1: text is drawn transparently.
    // Bit 5: the drawing is kept in memory. Bit 6: that memory has not been made yet.
    let state = 0x40
        | u16::from(mode == 0 || mode == 3)
        | u16::from(transparent) << 1
        | u16::from(auto_redraw) << 5;
    out.push(code);
    out.extend_from_slice(&mode.to_le_bytes());
    if mode == 0 {
        let Scale::User { left, top, x, y } =
            user_scale(block, context.environment, context.companions)?
        else {
            unreachable!("a user-defined scale");
        };
        for number in [left, top, x, y] {
            out.extend_from_slice(&number.to_le_bytes());
        }
    }
    out.extend_from_slice(&state.to_le_bytes());
    Ok(())
}

/// The scale a `ScaleMode` of zero gives the contents of `block`. `ScaleWidth` and
/// `ScaleHeight` divide the client area of the window; without them a unit is a twip.
pub fn user_scale(
    block: &BeginBlock,
    environment: &Environment,
    companions: Files<'_>,
) -> Result<Scale, FormError> {
    let number = |name| {
        value::find(block, name, companions)
            .map(|v| v.single())
            .transpose()
    };
    let factor = |name, axis| -> Result<f32, FormError> {
        let Some(units) = number(name)?.filter(|&units| units != 0.0) else {
            return Ok(1.0);
        };
        let area = client_area(block, environment, companions)?.ok_or_else(|| {
            FormError::MissingClientArea {
                control: block.name.clone(),
            }
        })?;
        let factor = unit_factor(area, environment, axis, units);
        // A factor too close to zero is refused, and the old one stays.
        Ok(if factor.abs() < SMALLEST_FACTOR {
            1.0
        } else {
            factor
        })
    };
    Ok(Scale::User {
        left: number("ScaleLeft")?.unwrap_or(0.0),
        top: number("ScaleTop")?.unwrap_or(0.0),
        x: factor("ScaleWidth", Axis::Horizontal)?,
        y: factor("ScaleHeight", Axis::Vertical)?,
    })
}

/// The client area the environment gives the window of `block`.
fn client_area<'e>(
    block: &BeginBlock,
    environment: &'e Environment,
    companions: Files<'_>,
) -> Result<Option<&'e ClientArea>, FormError> {
    let index = value::find(block, "Index", companions)
        .map(|v| v.short())
        .transpose()?;
    Ok(environment
        .client_areas
        .iter()
        .find(|a| a.control.eq_ignore_ascii_case(&block.name) && a.index == index))
}

/// The twips a unit stands for when `units` of them span the client area.
fn unit_factor(area: &ClientArea, environment: &Environment, axis: Axis, units: f32) -> f32 {
    let twips = match axis {
        Axis::Horizontal => environment.twips_per_pixel_x.wrapping_mul(area.width),
        Axis::Vertical => environment.twips_per_pixel_y.wrapping_mul(area.height),
    };
    (f64::from(twips as f32) / f64::from(units)) as f32
}

/// The scale of the contents of `block`, which has a coordinate system of its own.
pub fn own_scale(
    block: &BeginBlock,
    environment: &Environment,
    companions: Files<'_>,
) -> Result<Scale, FormError> {
    let Some(line) = value::find(block, "ScaleMode", companions) else {
        return Ok(Scale::TWIPS);
    };
    let mode = line.integer()?;
    if mode == 0 {
        return user_scale(block, environment, companions);
    }
    Scale::of_mode(mode, environment).ok_or_else(|| line.refused())
}

/// The number a text starts with, after any blanks: an optional sign and digits, kept
/// to 32 bits. Text that starts otherwise is zero.
fn leading_number(text: &[u8]) -> i32 {
    let mut rest = text;
    while let [first, tail @ ..] = rest {
        if !matches!(first, b' ' | 9..=13) {
            break;
        }
        rest = tail;
    }
    let negative = rest.first() == Some(&b'-');
    if matches!(rest.first(), Some(b'-' | b'+')) {
        rest = &rest[1..];
    }
    let number = rest
        .iter()
        .take_while(|b| b.is_ascii_digit())
        .fold(0i32, |n, &b| {
            n.wrapping_mul(10).wrapping_add(i32::from(b - b'0'))
        });
    if negative {
        number.wrapping_neg()
    } else {
        number
    }
}

/// The list of a list or combo box, or the numbers that go with it.
fn write_items(
    out: &mut Vec<u8>,
    property: &Property,
    block: &BeginBlock,
    context: &Context<'_>,
) -> Result<(), FormError> {
    let line = |name| value::find(block, name, context.companions);
    let list = line("List")
        .map(|v| v.list())
        .transpose()?
        .unwrap_or_default();
    // A box without entries stores neither.
    if list.is_empty() {
        return Ok(());
    }
    let items: Vec<Vec<u8>> = if property.kind == Kind::List {
        // The window keeps each entry up to its first NUL.
        list.iter()
            .map(|item| item.split(|&b| b == 0).next().unwrap_or_default().to_vec())
            .collect()
    } else {
        // Each entry has one number: a number past the last entry is dropped, and an
        // entry without one has zero.
        let data = line("ItemData")
            .map(|v| v.item_data())
            .transpose()?
            .unwrap_or_default();
        (0..list.len())
            .map(|i| {
                leading_number(data.get(i).map_or(&[][..], Vec::as_slice))
                    .to_string()
                    .into_bytes()
            })
            .collect()
    };
    let count = u16::try_from(items.len()).map_err(|_| FormError::TooLong)?;
    let longest = items.iter().map(Vec::len).max().unwrap_or(0).max(3);
    let longest = u16::try_from(longest).map_err(|_| FormError::TooLong)?;
    out.push(property.code);
    out.extend_from_slice(&count.to_le_bytes());
    out.extend_from_slice(&longest.to_le_bytes());
    for item in items {
        out.extend_from_slice(&(item.len() as u16).to_le_bytes());
        out.extend_from_slice(&item);
    }
    Ok(())
}
