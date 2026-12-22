//! Double-byte characters of the East Asian code pages: which of them stand for an ASCII
//! character, which may be part of a name, and how a name that holds them is spelled.

/// A double-byte code page a module can be written in.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum CodePage {
    Japanese,
    SimplifiedChinese,
    TraditionalChinese,
    Korean,
}

impl CodePage {
    /// The code page with this number.
    pub fn from_number(number: u16) -> Option<Self> {
        match number {
            932 => Some(Self::Japanese),
            936 => Some(Self::SimplifiedChinese),
            950 => Some(Self::TraditionalChinese),
            949 => Some(Self::Korean),
            _ => None,
        }
    }

    /// The ASCII character the double-byte character `code` is the full-width form of.
    pub fn ascii_of(self, code: u16) -> Option<u8> {
        FULL_WIDTH.iter().find_map(|&(ascii, count, codes)| {
            let first = codes[self as usize];
            (first != 0 && code >= first && code < first + u16::from(count)).then(|| ascii + (code - first) as u8)
        })
    }

    /// Whether a name can begin with the double-byte character `code`.
    pub fn begins_name(self, code: u16) -> bool {
        match self {
            Self::Japanese => !matches!(code, 0x8140 | 0x8143..=0x8151 | 0x815E..=0x8197 | 0x824F..=0x8258),
            Self::SimplifiedChinese => {
                !in_simplified_chinese_symbols(code) || matches!(code, 0xA3C1..=0xA3DA | 0xA3E1..=0xA3FA | 0xA4A1..=0xA4FE)
            }
            Self::TraditionalChinese => matches!(code, 0xA2CF..=0xA2FE | 0xA340..=0xF9DD),
            Self::Korean => is_korean_letter(code),
        }
    }

    /// Whether the double-byte character `code` can stand in a name after its first character.
    pub fn continues_name(self, code: u16) -> bool {
        match self {
            Self::Japanese => !matches!(code, 0x8140 | 0x8143..=0x8150 | 0x815E..=0x8197),
            Self::SimplifiedChinese => self.begins_name(code) || matches!(code, 0xA3B0..=0xA3B9 | 0xA3DF),
            Self::TraditionalChinese => self.begins_name(code) || matches!(code, 0xA1C5 | 0xA2AF..=0xA2B8),
            Self::Korean => is_korean_letter(code) || matches!(code, 0xA3B0..=0xA3B9 | 0xA3DF),
        }
    }

    /// Whether the single byte `b` is a half-width katakana letter.
    pub fn is_half_width_katakana(self, b: u8) -> bool {
        self == Self::Japanese && matches!(b, 0xA5..=0xDF)
    }

    /// The half-width form of a double-byte character of a name, or the character itself when it
    /// has none. A name is the same name in either width; see also [`Self::kept_name`].
    pub fn half_width_of(self, code: u16) -> Vec<u8> {
        let table = match self {
            Self::Japanese => JAPANESE,
            Self::SimplifiedChinese => SIMPLIFIED_CHINESE,
            Self::TraditionalChinese => TRADITIONAL_CHINESE,
            Self::Korean => KOREAN,
        };
        let kept = table
            .iter()
            .find(|run| code >= run.0 && code - run.0 < run.1)
            .map_or(u32::from(code), |run| run.2 + u32::from(code - run.0) * run.3);
        kept.to_be_bytes().into_iter().skip_while(|b| *b == 0).collect()
    }
}

impl CodePage {
    /// The bytes a name is kept as, given its bytes in half width. A Japanese name keeps its
    /// katakana in full width, a voiced or half-voiced mark joined to the letter before it; the
    /// other code pages keep the half width.
    pub fn kept_name(self, half: &[u8]) -> Vec<u8> {
        if self != Self::Japanese {
            return half.to_vec();
        }
        let mut kept = Vec::with_capacity(half.len() * 2);
        let mut rest = half;
        while let Some((&b, after)) = rest.split_first() {
            if self.is_lead_byte(b) && !after.is_empty() {
                kept.extend_from_slice(&rest[..2]);
                rest = &rest[2..];
                continue;
            }
            rest = after;
            if !self.is_half_width_katakana(b) {
                kept.push(b);
                continue;
            }
            let mut code = KATAKANA[usize::from(b - 0xA5)];
            if let Some(joined) = after.first().and_then(|mark| with_mark(b, *mark, code)) {
                code = joined;
                rest = &after[1..];
            }
            kept.extend_from_slice(&code.to_be_bytes());
        }
        kept
    }
}

impl CodePage {
    /// The bytes that tell whether two names, as they are kept, are the same name. Latin letters
    /// match in either case, a hiragana letter matches its katakana, and a Greek letter of the
    /// Korean code page matches in either case; other characters match themselves alone.
    pub fn name_key(self, name: &[u8]) -> Vec<u8> {
        let mut key = Vec::with_capacity(name.len());
        let mut rest = name;
        while let Some((&b, after)) = rest.split_first() {
            match after.first() {
                Some(&trail) if self.is_lead_byte(b) => {
                    let code = u16::from_be_bytes([b, trail]);
                    key.extend_from_slice(&self.matching_form(code).to_be_bytes());
                    rest = &after[1..];
                }
                _ => {
                    key.push(b.to_ascii_lowercase());
                    rest = after;
                }
            }
        }
        key
    }

    /// Whether `b` is the first byte of a double-byte character.
    pub fn is_lead_byte(self, b: u8) -> bool {
        match self {
            Self::Japanese => matches!(b, 0x81..=0x9F | 0xE0..=0xFC),
            _ => matches!(b, 0x81..=0xFE),
        }
    }

    fn matching_form(self, code: u16) -> u16 {
        match (self, code) {
            // The trail byte 0x7F is not used, which leaves a gap in the katakana.
            (Self::Japanese, 0x829F..=0x82DD) => code - 0x829F + 0x8340,
            (Self::Japanese, 0x82DE..=0x82F1) => code - 0x82DE + 0x8380,
            (Self::Korean, 0xA5C1..=0xA5D6 | 0xA5D8) => code + 0x20,
            _ => code,
        }
    }
}

/// The full-width letter that the half-width katakana `letter`, whose full-width form is `code`,
/// makes with the voiced (0xDE) or half-voiced (0xDF) `mark` after it, if there is one.
fn with_mark(letter: u8, mark: u8, code: u16) -> Option<u16> {
    match (letter, mark) {
        (0xB3, 0xDE) => Some(0x8394),
        (0xB6..=0xC4 | 0xCA..=0xCE, 0xDE) => Some(code + 1),
        (0xCA..=0xCE, 0xDF) => Some(code + 2),
        _ => None,
    }
}

/// The full-width forms of the half-width katakana from 0xA5 to 0xDF.
const KATAKANA: [u16; 59] = [
    0x8145, 0x8392, 0x8340, 0x8342, 0x8344, 0x8346, 0x8348, 0x8383, 0x8385, 0x8387,
    0x8362, 0x815B, 0x8341, 0x8343, 0x8345, 0x8347, 0x8349, 0x834A, 0x834C, 0x834E,
    0x8350, 0x8352, 0x8354, 0x8356, 0x8358, 0x835A, 0x835C, 0x835E, 0x8360, 0x8363,
    0x8365, 0x8367, 0x8369, 0x836A, 0x836B, 0x836C, 0x836D, 0x836E, 0x8371, 0x8374,
    0x8377, 0x837A, 0x837D, 0x837E, 0x8380, 0x8381, 0x8382, 0x8384, 0x8386, 0x8388,
    0x8389, 0x838A, 0x838B, 0x838C, 0x838D, 0x838F, 0x8393, 0x814A, 0x814B,
];

/// The rows of symbols and full-width forms of the simplified Chinese code page.
fn in_simplified_chinese_symbols(code: u16) -> bool {
    matches!(code >> 8, 0xA1..=0xAF) && matches!(code & 0xFF, 0xA1..=0xFE)
}

fn is_korean_letter(code: u16) -> bool {
    matches!(
        code,
        0xA3C1..=0xA3DA
            | 0xA3E1..=0xA3FA
            | 0xA1A2..=0xA1AA
            | 0xA1AC..=0xA1AD
            | 0xA1B2..=0xA1E6
            | 0xA1E8..=0xA1EF
            | 0xA2B1..=0xA2FC
            | 0xA400..=0xFFFF
    )
}

/// A run of double-byte characters and their half-width forms: the first character, how many
/// there are, the bytes of the first form as a number, and how far apart the forms are.
type HalfWidthRun = (u16, u16, u32, u32);

const JAPANESE: &[HalfWidthRun] = &[
    (0x8141, 1, 0xA4, 1), (0x8142, 1, 0xA1, 1), (0x8151, 1, 0x5F, 1), (0x815B, 1, 0xB0, 1),
    (0x824F, 10, 0x30, 1), (0x8260, 26, 0x41, 1), (0x8281, 26, 0x61, 1), (0x8340, 1, 0xA7, 1), (0x8341, 1, 0xB1, 1),
    (0x8342, 1, 0xA8, 1), (0x8343, 1, 0xB2, 1), (0x8344, 1, 0xA9, 1), (0x8345, 1, 0xB3, 1), (0x8346, 1, 0xAA, 1),
    (0x8347, 1, 0xB4, 1), (0x8348, 1, 0xAB, 1), (0x8349, 2, 0xB5, 1), (0x834B, 1, 0xB6DE, 1), (0x834C, 1, 0xB7, 1),
    (0x834D, 1, 0xB7DE, 1), (0x834E, 1, 0xB8, 1), (0x834F, 1, 0xB8DE, 1), (0x8350, 1, 0xB9, 1),
    (0x8351, 1, 0xB9DE, 1), (0x8352, 1, 0xBA, 1), (0x8353, 1, 0xBADE, 1), (0x8354, 1, 0xBB, 1),
    (0x8355, 1, 0xBBDE, 1), (0x8356, 1, 0xBC, 1), (0x8357, 1, 0xBCDE, 1), (0x8358, 1, 0xBD, 1),
    (0x8359, 1, 0xBDDE, 1), (0x835A, 1, 0xBE, 1), (0x835B, 1, 0xBEDE, 1), (0x835C, 1, 0xBF, 1),
    (0x835D, 1, 0xBFDE, 1), (0x835E, 1, 0xC0, 1), (0x835F, 1, 0xC0DE, 1), (0x8360, 1, 0xC1, 1),
    (0x8361, 1, 0xC1DE, 1), (0x8362, 1, 0xAF, 1), (0x8363, 1, 0xC2, 1), (0x8364, 1, 0xC2DE, 1), (0x8365, 1, 0xC3, 1),
    (0x8366, 1, 0xC3DE, 1), (0x8367, 1, 0xC4, 1), (0x8368, 1, 0xC4DE, 1), (0x8369, 6, 0xC5, 1),
    (0x836F, 2, 0xCADE, 1), (0x8371, 1, 0xCB, 1), (0x8372, 2, 0xCBDE, 1), (0x8374, 1, 0xCC, 1),
    (0x8375, 2, 0xCCDE, 1), (0x8377, 1, 0xCD, 1), (0x8378, 2, 0xCDDE, 1), (0x837A, 1, 0xCE, 1),
    (0x837B, 2, 0xCEDE, 1), (0x837D, 2, 0xCF, 1), (0x8380, 3, 0xD1, 1), (0x8383, 1, 0xAC, 1), (0x8384, 1, 0xD4, 1),
    (0x8385, 1, 0xAD, 1), (0x8386, 1, 0xD5, 1), (0x8387, 1, 0xAE, 1), (0x8388, 6, 0xD6, 1), (0x838F, 1, 0xDC, 1),
    (0x8392, 1, 0xA6, 1), (0x8393, 1, 0xDD, 1), (0x8394, 1, 0xB3DE, 1), (0x8790, 1, 0x81E0, 1),
    (0x8791, 1, 0x81DF, 1), (0x8792, 1, 0x81E7, 1), (0x8795, 1, 0x81E3, 1), (0x8796, 1, 0x81DB, 1),
    (0x8797, 1, 0x81DA, 1), (0x879A, 1, 0x81E6, 1), (0x879B, 1, 0x81BF, 1), (0x879C, 1, 0x81BE, 1),
    (0xED40, 35, 0xFA5C, 1), (0xED63, 28, 0xFA80, 1), (0xED80, 97, 0xFA9C, 1), (0xEDE1, 28, 0xFB40, 1),
    (0xEE40, 35, 0xFB5C, 1), (0xEE63, 28, 0xFB80, 1), (0xEE80, 97, 0xFB9C, 1), (0xEEE1, 12, 0xFC40, 1),
    (0xEEEF, 10, 0xFA40, 1), (0xEEF9, 1, 0x81CA, 1), (0xEEFA, 1, 0x7C, 1), (0xEEFB, 1, 0x27, 1), (0xEEFC, 1, 0x22, 1),
    (0xFA4A, 10, 0x8754, 1), (0xFA54, 1, 0x81CA, 1), (0xFA55, 1, 0x7C, 1), (0xFA56, 1, 0x27, 1), (0xFA57, 1, 0x22, 1),
    (0xFA58, 1, 0x878A, 1), (0xFA59, 1, 0x8782, 1), (0xFA5A, 1, 0x8784, 1), (0xFA5B, 1, 0x81E6, 1),
];

const SIMPLIFIED_CHINESE: &[HalfWidthRun] = &[
    (0xA3B0, 10, 0x30, 1), (0xA3C1, 26, 0x41, 1), (0xA3DF, 1, 0x5F, 1), (0xA3E1, 26, 0x61, 1), (0xA956, 1, 0x3F, 1),
    (0xA957, 1, 0x7C, 1), (0xA960, 3, 0x3F, 0), (0xA964, 1, 0xA9633F, 1),
];

const TRADITIONAL_CHINESE: &[HalfWidthRun] = &[
    (0xA2AF, 10, 0x30, 1), (0xA2CF, 26, 0x41, 1), (0xA2E9, 22, 0x61, 1), (0xA340, 4, 0x77, 1),
];

const KOREAN: &[HalfWidthRun] = &[
    (0xA1A2, 2, 0x3F, 0), (0xA1B8, 2, 0x3F, 0), (0xA3B0, 10, 0x30, 1), (0xA3C1, 26, 0x41, 1), (0xA3DF, 1, 0x5F, 1),
    (0xA3E1, 26, 0x61, 1), (0xABA1, 11, 0x3F, 0), (0xABAC, 1, 0x3F3F, 1), (0xABAD, 1, 0x3F, 1),
    (0xABAE, 1, 0x3F3F, 1), (0xABAF, 1, 0x3F, 1), (0xABB0, 1, 0x3F3F, 1), (0xABB1, 1, 0x3F, 1),
    (0xABB2, 1, 0x3F3F, 1), (0xABB3, 1, 0x3F, 1), (0xABB4, 1, 0x3F3F, 1), (0xABB5, 1, 0x3F, 1),
    (0xABB6, 1, 0x3F3F, 1), (0xABB7, 1, 0x3F, 1), (0xABB8, 1, 0x3F3F, 1), (0xABB9, 1, 0x3F, 1),
    (0xABBA, 1, 0x3F3F, 1), (0xABBB, 1, 0x3F, 1), (0xABBC, 1, 0x3F3F, 1), (0xABBD, 1, 0x3F, 1),
    (0xABBE, 1, 0x3F3F, 1), (0xABBF, 1, 0x3F, 1), (0xABC0, 1, 0x3F3F, 1), (0xABC1, 1, 0x3F, 1),
    (0xABC2, 1, 0x3F3F, 1), (0xABC3, 2, 0x3F, 0), (0xABC5, 1, 0x3F3F, 1), (0xABC6, 1, 0x3F, 1),
    (0xABC7, 1, 0x3F3F, 1), (0xABC8, 1, 0x3F, 1), (0xABC9, 1, 0x3F3F, 1), (0xABCA, 6, 0x3F, 0),
    (0xABD0, 2, 0x3F3F, 0), (0xABD2, 1, 0x3F, 1), (0xABD3, 2, 0x3F3F, 0), (0xABD5, 1, 0x3F, 1),
    (0xABD6, 2, 0x3F3F, 0), (0xABD8, 1, 0x3F, 1), (0xABD9, 2, 0x3F3F, 0), (0xABDB, 1, 0x3F, 1),
    (0xABDC, 2, 0x3F3F, 0), (0xABDE, 16, 0x3F, 0), (0xABEF, 1, 0x3F, 1), (0xABF2, 2, 0x3F, 0), (0xABF4, 1, 0x3F3F, 1),
];

/// The full-width spelling of ASCII characters in each double-byte code page, as
/// (ASCII character, how many consecutive characters follow it, the code of its full-width
/// form in code pages 932, 936, 950 and 949). A pair of source bytes with one of these codes
/// stands for the ASCII character.
const FULL_WIDTH: [(u8, u8, [u16; 4]); 32] = [
    (b'>', 1, [0x8184, 0xa3be, 0xa1d6, 0xa3be]),
    (b'<', 1, [0x8183, 0xa3bc, 0xa1d5, 0xa3bc]),
    (b'=', 1, [0x8181, 0xa3bd, 0xa1d7, 0xa3bd]),
    (b':', 1, [0x8146, 0xa3ba, 0xa147, 0xa3ba]),
    (b' ', 1, [0x8140, 0xa1a1, 0xa140, 0xa1a1]),
    (b'%', 1, [0x8193, 0xa3a5, 0xa248, 0xa3a5]),
    (b'&', 1, [0x8195, 0xa3a6, 0xa1ae, 0xa3a6]),
    (b'!', 1, [0x8149, 0xa3a1, 0xa149, 0xa3a1]),
    (b'#', 1, [0x8194, 0xa3a3, 0xa1ad, 0xa3a3]),
    (b'$', 1, [0x8190, 0xa3a4, 0xa243, 0xa3a4]),
    (b'@', 1, [0x8197, 0xa3c0, 0xa249, 0xa3c0]),
    (b'[', 1, [0x816d, 0xa3db, 0xa165, 0xa3db]),
    (b']', 1, [0x816e, 0xa3dd, 0xa166, 0xa3dd]),
    (b',', 1, [0x8143, 0xa3ac, 0xa141, 0xa3a7]),
    (b'.', 1, [0x8144, 0xa3ae, 0xa144, 0xa3ae]),
    (b'+', 1, [0x817b, 0xa3ab, 0xa1cf, 0xa3ab]),
    (b'-', 1, [0x817c, 0xa3ad, 0xa1d0, 0xa3ad]),
    (b'"', 1, [0x8167, 0xa3a2, 0xa1a7, 0xa3a2]),
    (b'"', 1, [0x8168, 0xa3a2, 0xa1a8, 0xa3a2]),
    (b'\'', 1, [0x8166, 0xa3a7, 0xa141, 0xa1af]),
    (b'(', 1, [0x8169, 0xa3a8, 0xa15d, 0xa3a8]),
    (b')', 1, [0x816a, 0xa3a9, 0xa15e, 0xa3a9]),
    (b'/', 1, [0x815e, 0xa3af, 0xa1fe, 0xa3af]),
    (b'?', 1, [0x8148, 0xa3bf, 0xa1ec, 0xa3bf]),
    (b'?', 1, [0x8148, 0xa3bf, 0xa148, 0xa3bf]),
    (b'^', 1, [0x814f, 0xa3de, 0x0000, 0xa3de]),
    (b'*', 1, [0x8196, 0xa3aa, 0xa1af, 0xa3aa]),
    (b'A', 26, [0x8260, 0xa3c1, 0xa2cf, 0xa3c1]),
    (b'a', 26, [0x8281, 0xa3e1, 0xa2e9, 0xa3e1]),
    (b'e', 1, [0x8285, 0xa3e5, 0xa2ed, 0xa3e5]),
    (b'E', 1, [0x8264, 0xa3c5, 0xa2d3, 0xa3c5]),
    (b'0', 10, [0x824f, 0xa3b0, 0xa2af, 0xa3b0]),
];
