//! The number of a menu shortcut key, from its designer spelling.

/// The function keys a shortcut may name; F10 is not one of them.
const FUNCTION_KEYS: [&[u8]; 11] = [
    b"{F1}", b"{F2}", b"{F3}", b"{F4}", b"{F5}", b"{F6}", b"{F7}", b"{F8}", b"{F9}", b"{F11}",
    b"{F12}",
];

/// The numbers of F1 alone, with Ctrl, with Shift and with both; the keys follow in turn,
/// leaving F10's number unused.
const FIRST_FUNCTION_KEY: [i16; 4] = [27, 39, 51, 63];

/// The number of the shortcut spelled `text`, in the ANSI code page; `None` for a
/// spelling that names no shortcut.
pub fn number(text: &[u8]) -> Option<i16> {
    let (&first, &second) = (text.first()?, text.get(1)?);
    if first == second {
        return None;
    }
    // Ctrl with a letter.
    if first == b'^' && text.len() == 2 {
        if let Some(upper) = upper_letter(second) {
            return Some(i16::from(upper) - i16::from(b'@')).filter(|&n| n <= LAST);
        }
    }
    let control = first == b'^' || second == b'^';
    let shift = first == b'+' || second == b'+';
    let key = &text[usize::from(control) + usize::from(shift)..];
    let is = |name: &[u8]| key.eq_ignore_ascii_case(name);
    if let Some(index) = FUNCTION_KEYS.iter().position(|name| is(name)) {
        // F11 and F12 come after the place F10 would have.
        let place = if index < 9 { index } else { index + 1 };
        let group = usize::from(control) + 2 * usize::from(shift);
        return Some(FIRST_FUNCTION_KEY[group] + place as i16);
    }
    if is(b"{INSERT}") {
        return match (first, second) {
            (b'^', b'{') => Some(75),
            (b'+', b'{') => Some(76),
            _ => None,
        };
    }
    if is(b"{DEL}") || is(b"{DELETE}") {
        return match (first, second) {
            (b'{', _) => Some(77),
            (b'+', b'{') => Some(78),
            _ => None,
        };
    }
    (is(b"%{BS}") || is(b"%{BKSP}") || is(b"%{BACKSPACE}")).then_some(LAST)
}

/// The number of Alt+Backspace, the highest there is.
const LAST: i16 = 79;

/// The capital of a letter of the Windows-1252 code page; `None` for anything else.
fn upper_letter(byte: u8) -> Option<u8> {
    match byte {
        b'a'..=b'z' => Some(byte - 0x20),
        b'A'..=b'Z' | 0x83 | 0x8A | 0x8C | 0x8E | 0x9F | 0xAA | 0xB5 | 0xBA => Some(byte),
        0x9A | 0x9C | 0x9E => Some(byte - 0x10),
        0xC0..=0xD6 | 0xD8..=0xDF => Some(byte),
        0xE0..=0xF6 | 0xF8..=0xFE => Some(byte - 0x20),
        0xFF => Some(0x9F),
        _ => None,
    }
}
