//! Conversion of designer coordinates to the twips stored in the compiled form.

/// What the build machine contributes to a compiled form.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Environment {
    /// 1440 divided by the screen's horizontal pixels per inch.
    pub twips_per_pixel_x: i32,
    /// 1440 divided by the screen's vertical pixels per inch.
    pub twips_per_pixel_y: i32,
    /// The font a form has when it names none.
    pub default_font: vb6_formats::frx::records::StdFontRecord,
    /// The font a form, and each control, of a file of version 1 or 2 starts with:
    /// the same face and size, by default in bold.
    pub old_default_font: vb6_formats::frx::records::StdFontRecord,
    /// The width and height in pixels of the average character of the system font,
    /// which `Char(n)` measures count in.
    pub character_size: (i32, i32),
    /// The installed font faces.
    pub installed_fonts: Vec<InstalledFont>,
    pub scroll_bars: ScrollBarMetrics,
    /// The client areas of the windows whose contents are measured in a user-defined
    /// scale with a `ScaleWidth` or `ScaleHeight`.
    pub client_areas: Vec<ClientArea>,
    /// The windows of the simple combo boxes, the lists with `IntegralHeight` and the
    /// file lists, whose stored height the system settles.
    pub list_windows: Vec<ListWindow>,
    /// The width and height in pixels of a thin window border.
    pub window_border: (i32, i32),
    /// The sizes of the pictures that give a picture box or an image its size and
    /// whose format does not fix it: icons, cursors and metafiles.
    pub picture_sizes: Vec<PictureSize>,
    /// The windows of the forms whose designer section gives no client area with a
    /// width and a height.
    pub form_windows: Vec<FormWindow>,
}

/// The client area that the window of a form reports, in pixels, when the form was not
/// given one: it gets a window of 320 by 240 whose frame takes part of that.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FormWindow {
    pub control: String,
    pub left: i32,
    pub top: i32,
    pub width: i32,
    pub height: i32,
}

/// The size on screen of the picture of one control.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PictureSize {
    pub control: String,
    /// The place in a control array.
    pub index: Option<i16>,
    pub width: i32,
    pub height: i32,
}

/// What the system makes of the window of one list or combo box.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ListWindow {
    pub control: String,
    /// The place in a control array.
    pub index: Option<i16>,
    /// The height in pixels of the window after it is given the size the form asks for.
    pub height: i32,
    /// The least height in pixels the window allows: for a simple combo box twice the
    /// top of its edit field plus the height of that field, for the lists zero.
    pub minimum_height: i32,
}

/// The client area, in pixels, of the window of one control.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ClientArea {
    pub control: String,
    /// The place in a control array.
    pub index: Option<i16>,
    pub width: i32,
    pub height: i32,
}

/// A font face of the system.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct InstalledFont {
    pub name: Vec<u8>,
    /// The character set the system lists first for the face.
    pub charset: u8,
}

impl Environment {
    /// The character set of the face of this name, if it is installed.
    pub fn charset_of(&self, name: &[u8]) -> Option<u8> {
        self.installed_fonts
            .iter()
            .find(|f| f.name.eq_ignore_ascii_case(name))
            .map(|f| f.charset)
    }
}

/// The system's scroll bar sizes in pixels.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ScrollBarMetrics {
    /// Width of a vertical scroll bar.
    pub vertical_width: i32,
    /// Height of the arrow button of a vertical scroll bar.
    pub vertical_arrow_height: i32,
    /// Height of a horizontal scroll bar.
    pub horizontal_height: i32,
    /// Width of the arrow button of a horizontal scroll bar.
    pub horizontal_arrow_width: i32,
}

/// The direction a number is measured in.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Axis {
    Horizontal,
    Vertical,
}

/// The coordinate system of a container.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Scale {
    /// A fixed number of twips per unit, as a fraction for each axis.
    Ratio {
        x: (i32, i32),
        y: (i32, i32),
    },
    Pixels {
        x: f32,
        y: f32,
    },
    /// A scale of the designer's own: the number at the left and top edges, and the
    /// twips per unit on each axis.
    User {
        left: f32,
        top: f32,
        x: f32,
        y: f32,
    },
}

impl Scale {
    pub const TWIPS: Scale = Scale::Ratio {
        x: (1, 1),
        y: (1, 1),
    };

    /// The scale of a `ScaleMode` value; `None` for a user-defined scale and unknown modes.
    pub fn of_mode(mode: i32, environment: &Environment) -> Option<Scale> {
        let same = |num, den| Scale::Ratio {
            x: (num, den),
            y: (num, den),
        };
        Some(match mode {
            1 => Scale::TWIPS,
            2 => same(20, 1),
            3 => Scale::Pixels {
                x: environment.twips_per_pixel_x as f32,
                y: environment.twips_per_pixel_y as f32,
            },
            4 => Scale::Ratio {
                x: (120, 1),
                y: (240, 1),
            },
            5 => same(1440, 1),
            6 => same(7937, 140),
            7 => same(7937, 14),
            _ => return None,
        })
    }

    /// The twips stored for a `Left` or `Top` line of a control in this container. The
    /// designer section always gives these in twips. A container measured in twips rounds
    /// the number; any other drops the fraction, turns the whole number into its own units
    /// and turns those back into twips.
    pub fn position(self, axis: Axis, value: f32) -> i32 {
        if self == Scale::TWIPS {
            to_long(value)
        } else {
            self.coordinate(axis, self.units_of(axis, value) + self.origin(axis))
        }
    }

    /// The twips stored for a `Width` or `Height` line, read like [`Scale::position`]
    /// except that a container with units of its own takes the size without its sign.
    /// `None` for a size below zero, which a control refuses.
    pub fn size(self, axis: Axis, value: f32) -> Option<i32> {
        let twips = if self == Scale::TWIPS {
            to_long(value)
        } else {
            self.length(axis, self.units_of(axis, value).abs())
        };
        (twips >= 0).then_some(twips)
    }

    /// The whole twips of `value` as a length in this container's units.
    fn units_of(self, axis: Axis, value: f32) -> f32 {
        // Only the low 32 bits of the whole number are kept.
        let whole = f64::from(value as i64 as i32);
        let units = match (self, axis) {
            (Scale::Ratio { x: (num, den), .. }, Axis::Horizontal)
            | (Scale::Ratio { y: (num, den), .. }, Axis::Vertical) => {
                whole * f64::from(den) / f64::from(num)
            }
            (Scale::Pixels { x, .. }, Axis::Horizontal) => whole / f64::from(x),
            (Scale::Pixels { y, .. }, Axis::Vertical) => whole / f64::from(y),
            (Scale::User { x, .. }, Axis::Horizontal) => whole / f64::from(x),
            (Scale::User { y, .. }, Axis::Vertical) => whole / f64::from(y),
        };
        units as f32
    }

    /// The number at the left or top edge.
    fn origin(self, axis: Axis) -> f32 {
        match (self, axis) {
            (Scale::User { left, .. }, Axis::Horizontal) => left,
            (Scale::User { top, .. }, Axis::Vertical) => top,
            _ => 0.0,
        }
    }

    /// A position, given in this container's units, in twips.
    pub fn coordinate(self, axis: Axis, value: f32) -> i32 {
        match self {
            Scale::User { left, top, x, y } => {
                let (origin, factor) = match axis {
                    Axis::Horizontal => (left, x),
                    Axis::Vertical => (top, y),
                };
                let twips = (f64::from(value) - f64::from(origin)) * f64::from(factor);
                to_long(twips as f32)
            }
            _ => self.length(axis, value),
        }
    }

    /// A horizontal length in twips.
    pub fn x(self, value: f32) -> i32 {
        self.length(Axis::Horizontal, value)
    }

    /// A vertical length in twips.
    pub fn y(self, value: f32) -> i32 {
        self.length(Axis::Vertical, value)
    }

    /// A length, given in this container's units, in twips.
    pub fn length(self, axis: Axis, value: f32) -> i32 {
        match (self, axis) {
            (Scale::Ratio { x: fraction, .. }, Axis::Horizontal)
            | (Scale::Ratio { y: fraction, .. }, Axis::Vertical) => ratio(value, fraction),
            (Scale::Pixels { x: factor, .. }, Axis::Horizontal)
            | (Scale::Pixels { y: factor, .. }, Axis::Vertical)
            | (Scale::User { x: factor, .. }, Axis::Horizontal)
            | (Scale::User { y: factor, .. }, Axis::Vertical) => to_long(value * factor),
        }
    }
}

fn ratio(value: f32, (num, den): (i32, i32)) -> i32 {
    let exact = f64::from(value) * f64::from(num) / f64::from(den);
    to_long(exact as f32)
}

/// The nearest whole number, ties to even; a number too large for 32 bits gives the
/// smallest one.
fn to_long(value: f32) -> i32 {
    let rounded = f64::from(value).round_ties_even();
    if (f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&rounded) {
        rounded as i32
    } else {
        i32::MIN
    }
}
