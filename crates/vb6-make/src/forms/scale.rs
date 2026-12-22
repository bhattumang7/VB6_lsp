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

    /// A horizontal position or length in twips.
    pub fn x(self, value: f32) -> i32 {
        match self {
            Scale::Ratio { x, .. } => ratio(value, x),
            Scale::Pixels { x, .. } => (value * x).round_ties_even() as i32,
        }
    }

    /// A vertical position or length in twips.
    pub fn y(self, value: f32) -> i32 {
        match self {
            Scale::Ratio { y, .. } => ratio(value, y),
            Scale::Pixels { y, .. } => (value * y).round_ties_even() as i32,
        }
    }
}

fn ratio(value: f32, (num, den): (i32, i32)) -> i32 {
    let exact = f64::from(value) * f64::from(num) / f64::from(den);
    (exact as f32).round_ties_even() as i32
}
