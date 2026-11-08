//! The declared properties of an image list: from `<list>.<Property>` entries of the resource
//! file and from the assignments in the designer source file.

use std::collections::BTreeMap;

use super::resx::ResxEntry;

/// Properties declared for one image list.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ListProperties {
    /// `ImageSize` as (width, height).
    pub image_size: Option<(u32, u32)>,
    /// `ColorDepth` as its enum member name, for example `Depth8Bit`.
    pub color_depth: Option<String>,
    /// `TransparentColor` as a colour name or `r, g, b`.
    pub transparent_color: Option<String>,
    /// Image key names by image index, from the designer source only.
    pub keys: BTreeMap<usize, String>,
}

/// Properties by image list name.
pub type PropertyMap = BTreeMap<String, ListProperties>;

/// How an image list's transparent colour setting reads.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ColourSetting {
    /// No colour key: transparency comes from the stream's mask or alpha.
    Transparent,
    Rgb(u8, u8, u8),
    /// A name the reader does not know.
    Unknown(String),
}

/// Read the properties declared by resource file entries named `<list>.<Property>`.
pub fn from_entries(entries: &[ResxEntry], map: &mut PropertyMap) {
    for entry in entries {
        let Some((list, property)) = entry.name.rsplit_once('.') else { continue };
        match property {
            "ImageSize" => {
                if let Some(size) = parse_size(&entry.value) {
                    map.entry(list.to_string()).or_default().image_size = Some(size);
                }
            }
            "ColorDepth" => {
                map.entry(list.to_string()).or_default().color_depth = Some(entry.value.clone());
            }
            "TransparentColor" => {
                map.entry(list.to_string()).or_default().transparent_color = Some(entry.value.clone());
            }
            _ => {}
        }
    }
}

/// Read the assignments of a designer source file; they win over the resource file's entries.
pub fn from_designer(text: &str, map: &mut PropertyMap) {
    for line in text.lines() {
        let line = line.trim();
        let line = line.strip_prefix("this.").unwrap_or(line);
        let Some((list, rest)) = line.split_once('.') else { continue };
        if list.is_empty() || !list.chars().all(|c| c.is_alphanumeric() || c == '_') {
            continue;
        }
        if let Some(rest) = rest.strip_prefix("Images.SetKeyName(") {
            if let Some((index, key)) = parse_set_key_name(rest) {
                map.entry(list.to_string()).or_default().keys.insert(index, key);
            }
        } else if let Some(rest) = rest.strip_prefix("ImageSize") {
            if let Some(size) = rest.split_once('(').and_then(|(_, args)| parse_size(args.trim_end_matches(';').trim_end_matches(')'))) {
                map.entry(list.to_string()).or_default().image_size = Some(size);
            }
        } else if let Some(rest) = rest.strip_prefix("ColorDepth") {
            if let Some(member) = rest.rsplit_once('.').map(|(_, m)| m.trim_end_matches(';').trim()) {
                map.entry(list.to_string()).or_default().color_depth = Some(member.to_string());
            }
        } else if let Some(rest) = rest.strip_prefix("TransparentColor") {
            if let Some(colour) = designer_colour(rest) {
                map.entry(list.to_string()).or_default().transparent_color = Some(colour);
            }
        }
    }
}

/// `"16, 16"` as (16, 16).
fn parse_size(text: &str) -> Option<(u32, u32)> {
    let (w, h) = text.split_once(',')?;
    Some((w.trim().parse().ok()?, h.trim().parse().ok()?))
}

/// `0, "KEY");` as (0, "KEY").
fn parse_set_key_name(args: &str) -> Option<(usize, String)> {
    let (index, rest) = args.split_once(',')?;
    let rest = rest.trim().strip_prefix('"')?;
    let mut key = String::new();
    let mut chars = rest.chars();
    loop {
        match chars.next()? {
            '"' => return Some((index.trim().parse().ok()?, key)),
            '\\' => match chars.next()? {
                'n' => key.push('\n'),
                't' => key.push('\t'),
                'r' => key.push('\r'),
                '0' => key.push('\0'),
                'u' => {
                    let hex: String = chars.by_ref().take(4).collect();
                    key.push(char::from_u32(u32::from_str_radix(&hex, 16).ok()?)?);
                }
                other => key.push(other),
            },
            c => key.push(c),
        }
    }
}

/// The right-hand side of a `TransparentColor = ...;` assignment as a colour name or `r, g, b`.
fn designer_colour(rest: &str) -> Option<String> {
    let value = rest.trim().strip_prefix('=')?.trim().trim_end_matches(';').trim();
    if let Some(args) = value.split_once("FromArgb(").map(|(_, a)| a) {
        let numbers: Vec<u32> = args
            .split(|c: char| !c.is_ascii_digit())
            .filter(|s| !s.is_empty())
            .filter_map(|s| s.parse().ok())
            .collect();
        let rgb = numbers.get(numbers.len().checked_sub(3)?..)?;
        return Some(format!("{}, {}, {}", rgb[0], rgb[1], rgb[2]));
    }
    value.rsplit_once('.').map(|(_, name)| name.to_string())
}

/// Interpret a colour setting.
pub fn parse_colour(text: &str) -> ColourSetting {
    let text = text.trim();
    if text.eq_ignore_ascii_case("transparent") {
        return ColourSetting::Transparent;
    }
    let parts: Vec<&str> = text.split(',').map(str::trim).collect();
    if (parts.len() == 3 || parts.len() == 4) && parts.iter().all(|p| p.parse::<u8>().is_ok()) {
        let n: Vec<u8> = parts.iter().map(|p| p.parse().unwrap_or(0)).collect();
        let at = n.len() - 3;
        return ColourSetting::Rgb(n[at], n[at + 1], n[at + 2]);
    }
    match NAMED_COLOURS.iter().find(|(name, _)| name.eq_ignore_ascii_case(text)) {
        Some((_, rgb)) => ColourSetting::Rgb((rgb >> 16) as u8, (rgb >> 8) as u8, *rgb as u8),
        None => ColourSetting::Unknown(text.to_string()),
    }
}

/// The named colours of the drawing library, as `0xRRGGBB`.
const NAMED_COLOURS: &[(&str, u32)] = &[
    ("AliceBlue", 0xF0F8FF), ("AntiqueWhite", 0xFAEBD7), ("Aqua", 0x00FFFF), ("Aquamarine", 0x7FFFD4),
    ("Azure", 0xF0FFFF), ("Beige", 0xF5F5DC), ("Bisque", 0xFFE4C4), ("Black", 0x000000),
    ("BlanchedAlmond", 0xFFEBCD), ("Blue", 0x0000FF), ("BlueViolet", 0x8A2BE2), ("Brown", 0xA52A2A),
    ("BurlyWood", 0xDEB887), ("CadetBlue", 0x5F9EA0), ("Chartreuse", 0x7FFF00), ("Chocolate", 0xD2691E),
    ("Coral", 0xFF7F50), ("CornflowerBlue", 0x6495ED), ("Cornsilk", 0xFFF8DC), ("Crimson", 0xDC143C),
    ("Cyan", 0x00FFFF), ("DarkBlue", 0x00008B), ("DarkCyan", 0x008B8B), ("DarkGoldenrod", 0xB8860B),
    ("DarkGray", 0xA9A9A9), ("DarkGreen", 0x006400), ("DarkKhaki", 0xBDB76B), ("DarkMagenta", 0x8B008B),
    ("DarkOliveGreen", 0x556B2F), ("DarkOrange", 0xFF8C00), ("DarkOrchid", 0x9932CC), ("DarkRed", 0x8B0000),
    ("DarkSalmon", 0xE9967A), ("DarkSeaGreen", 0x8FBC8F), ("DarkSlateBlue", 0x483D8B), ("DarkSlateGray", 0x2F4F4F),
    ("DarkTurquoise", 0x00CED1), ("DarkViolet", 0x9400D3), ("DeepPink", 0xFF1493), ("DeepSkyBlue", 0x00BFFF),
    ("DimGray", 0x696969), ("DodgerBlue", 0x1E90FF), ("Firebrick", 0xB22222), ("FloralWhite", 0xFFFAF0),
    ("ForestGreen", 0x228B22), ("Fuchsia", 0xFF00FF), ("Gainsboro", 0xDCDCDC), ("GhostWhite", 0xF8F8FF),
    ("Gold", 0xFFD700), ("Goldenrod", 0xDAA520), ("Gray", 0x808080), ("Green", 0x008000),
    ("GreenYellow", 0xADFF2F), ("Honeydew", 0xF0FFF0), ("HotPink", 0xFF69B4), ("IndianRed", 0xCD5C5C),
    ("Indigo", 0x4B0082), ("Ivory", 0xFFFFF0), ("Khaki", 0xF0E68C), ("Lavender", 0xE6E6FA),
    ("LavenderBlush", 0xFFF0F5), ("LawnGreen", 0x7CFC00), ("LemonChiffon", 0xFFFACD), ("LightBlue", 0xADD8E6),
    ("LightCoral", 0xF08080), ("LightCyan", 0xE0FFFF), ("LightGoldenrodYellow", 0xFAFAD2), ("LightGray", 0xD3D3D3),
    ("LightGreen", 0x90EE90), ("LightPink", 0xFFB6C1), ("LightSalmon", 0xFFA07A), ("LightSeaGreen", 0x20B2AA),
    ("LightSkyBlue", 0x87CEFA), ("LightSlateGray", 0x778899), ("LightSteelBlue", 0xB0C4DE), ("LightYellow", 0xFFFFE0),
    ("Lime", 0x00FF00), ("LimeGreen", 0x32CD32), ("Linen", 0xFAF0E6), ("Magenta", 0xFF00FF),
    ("Maroon", 0x800000), ("MediumAquamarine", 0x66CDAA), ("MediumBlue", 0x0000CD), ("MediumOrchid", 0xBA55D3),
    ("MediumPurple", 0x9370DB), ("MediumSeaGreen", 0x3CB371), ("MediumSlateBlue", 0x7B68EE), ("MediumSpringGreen", 0x00FA9A),
    ("MediumTurquoise", 0x48D1CC), ("MediumVioletRed", 0xC71585), ("MidnightBlue", 0x191970), ("MintCream", 0xF5FFFA),
    ("MistyRose", 0xFFE4E1), ("Moccasin", 0xFFE4B5), ("NavajoWhite", 0xFFDEAD), ("Navy", 0x000080),
    ("OldLace", 0xFDF5E6), ("Olive", 0x808000), ("OliveDrab", 0x6B8E23), ("Orange", 0xFFA500),
    ("OrangeRed", 0xFF4500), ("Orchid", 0xDA70D6), ("PaleGoldenrod", 0xEEE8AA), ("PaleGreen", 0x98FB98),
    ("PaleTurquoise", 0xAFEEEE), ("PaleVioletRed", 0xDB7093), ("PapayaWhip", 0xFFEFD5), ("PeachPuff", 0xFFDAB9),
    ("Peru", 0xCD853F), ("Pink", 0xFFC0CB), ("Plum", 0xDDA0DD), ("PowderBlue", 0xB0E0E6),
    ("Purple", 0x800080), ("Red", 0xFF0000), ("RosyBrown", 0xBC8F8F), ("RoyalBlue", 0x4169E1),
    ("SaddleBrown", 0x8B4513), ("Salmon", 0xFA8072), ("SandyBrown", 0xF4A460), ("SeaGreen", 0x2E8B57),
    ("SeaShell", 0xFFF5EE), ("Sienna", 0xA0522D), ("Silver", 0xC0C0C0), ("SkyBlue", 0x87CEEB),
    ("SlateBlue", 0x6A5ACD), ("SlateGray", 0x708090), ("Snow", 0xFFFAFA), ("SpringGreen", 0x00FF7F),
    ("SteelBlue", 0x4682B4), ("Tan", 0xD2B48C), ("Teal", 0x008080), ("Thistle", 0xD8BFD8),
    ("Tomato", 0xFF6347), ("Turquoise", 0x40E0D0), ("Violet", 0xEE82EE), ("Wheat", 0xF5DEB3),
    ("White", 0xFFFFFF), ("WhiteSmoke", 0xF5F5F5), ("Yellow", 0xFFFF00), ("YellowGreen", 0x9ACD32),
];
