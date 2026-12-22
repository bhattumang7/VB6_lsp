//! Names in the Windows ANSI code page (1252).

/// The characters of the bytes 0x80-0x9F; a byte that names no character stands for itself.
const HIGH: [char; 32] = [
    '\u{20AC}', '\u{81}', '\u{201A}', '\u{192}', '\u{201E}', '\u{2026}', '\u{2020}', '\u{2021}', '\u{2C6}',
    '\u{2030}', '\u{160}', '\u{2039}', '\u{152}', '\u{8D}', '\u{17D}', '\u{8F}', '\u{90}', '\u{2018}',
    '\u{2019}', '\u{201C}', '\u{201D}', '\u{2022}', '\u{2013}', '\u{2014}', '\u{2DC}', '\u{2122}', '\u{161}',
    '\u{203A}', '\u{153}', '\u{9D}', '\u{17E}', '\u{178}',
];

pub(crate) fn decode(byte: u8) -> char {
    match byte {
        0x80..=0x9F => HIGH[usize::from(byte - 0x80)],
        _ => char::from(byte),
    }
}

/// The bytes of a name; a NUL ends it.
pub(crate) fn encode(name: &str) -> Vec<u8> {
    name.chars()
        .take_while(|&c| c != '\0')
        .map(|c| match u32::from(c) {
            code @ (0..=0x7F | 0xA0..=0xFF) => code as u8,
            _ => match HIGH.iter().position(|&high| high == c) {
                Some(index) => 0x80 + index as u8,
                None => unimplemented!("best-fit conversion of {c:?} to the ANSI code page"),
            },
        })
        .collect()
}
