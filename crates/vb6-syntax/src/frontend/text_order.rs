//! The order of text where case does not count: the order of the words of a dictionary (English,
//! United States).
//!
//! Characters are compared by a class first (punctuation, symbols, digits, letters) and by their
//! place in it. Upper and lower case, and a digit and its raised form, are the same. An accent
//! counts only when nothing else differs, and so do the apostrophe, the hyphens and the control
//! characters: `co-op` stands next to `coop`. The letters that join two others (`Æ`, `Œ`, `Þ`,
//! `ß`) are read as the two.

use std::cmp::Ordering;

/// The class of the characters that are not compared at all.
const IGNORED: u8 = 0;
/// The class of the characters that count only when nothing else differs.
const MINOR: u8 = 6;
/// The class of the characters that have no weight of their own.
const UNKNOWN: u8 = 255;

/// The class of a character, its place in the class, and its accent.
type Weight = (u8, u8, u8);

/// The weights of U+0000 to U+00FF; the letters that join two others have none.
#[rustfmt::skip]
const WEIGHTS: [Weight; 256] = [
    (0, 0, 0), (6, 3, 2), (6, 4, 2), (6, 5, 2), (6, 6, 2), (6, 7, 2), (6, 8, 2), (6, 9, 2), (6, 10, 2), (7, 5, 2),
    (7, 6, 2), (7, 7, 2), (7, 8, 2), (7, 9, 2), (6, 11, 2), (6, 12, 2), (6, 13, 2), (6, 14, 2), (6, 15, 2),
    (6, 16, 2), (6, 17, 2), (6, 18, 2), (6, 19, 2), (6, 20, 2), (6, 21, 2), (6, 22, 2), (6, 23, 2), (6, 24, 2),
    (6, 25, 2), (6, 26, 2), (6, 27, 2), (6, 28, 2), (7, 2, 2), (7, 28, 2), (7, 29, 2), (7, 31, 2), (7, 33, 2),
    (7, 35, 2), (7, 37, 2), (6, 128, 2), (7, 39, 2), (7, 42, 2), (7, 45, 2), (8, 3, 2), (7, 47, 2), (6, 130, 2),
    (7, 51, 2), (7, 53, 2), (13, 3, 2), (13, 26, 2), (13, 28, 2), (13, 30, 2), (13, 32, 2), (13, 34, 2),
    (13, 36, 2), (13, 38, 2), (13, 40, 2), (13, 42, 2), (7, 55, 2), (7, 58, 2), (8, 14, 2), (8, 18, 2), (8, 20, 2),
    (7, 60, 2), (7, 62, 2), (14, 2, 2), (14, 9, 2), (14, 10, 2), (14, 26, 2), (14, 33, 2), (14, 35, 2),
    (14, 37, 2), (14, 44, 2), (14, 50, 2), (14, 53, 2), (14, 54, 2), (14, 72, 2), (14, 81, 2), (14, 112, 2),
    (14, 124, 2), (14, 126, 2), (14, 137, 2), (14, 138, 2), (14, 145, 2), (14, 153, 2), (14, 159, 2), (14, 162, 2),
    (14, 164, 2), (14, 166, 2), (14, 167, 2), (14, 169, 2), (7, 63, 2), (7, 65, 2), (7, 66, 2), (7, 67, 2),
    (7, 68, 2), (7, 72, 2), (14, 2, 2), (14, 9, 2), (14, 10, 2), (14, 26, 2), (14, 33, 2), (14, 35, 2),
    (14, 37, 2), (14, 44, 2), (14, 50, 2), (14, 53, 2), (14, 54, 2), (14, 72, 2), (14, 81, 2), (14, 112, 2),
    (14, 124, 2), (14, 126, 2), (14, 137, 2), (14, 138, 2), (14, 145, 2), (14, 153, 2), (14, 159, 2), (14, 162, 2),
    (14, 164, 2), (14, 166, 2), (14, 167, 2), (14, 169, 2), (7, 74, 2), (7, 76, 2), (7, 78, 2), (7, 80, 2),
    (6, 29, 2), (12, 250, 29), (12, 250, 30), (12, 250, 31), (12, 250, 32), (12, 250, 33), (12, 250, 34),
    (12, 250, 35), (12, 250, 36), (12, 250, 37), (12, 250, 38), (12, 250, 39), (12, 250, 40), (12, 250, 41),
    (12, 250, 42), (12, 250, 43), (12, 250, 44), (12, 250, 45), (12, 250, 46), (12, 250, 47), (12, 250, 48),
    (12, 250, 49), (12, 250, 50), (12, 250, 51), (12, 250, 52), (12, 250, 53), (12, 250, 54), (12, 250, 55),
    (12, 250, 56), (12, 250, 57), (12, 250, 58), (12, 250, 59), (12, 250, 60), (7, 4, 2), (7, 81, 2), (7, 151, 2),
    (7, 152, 2), (7, 153, 2), (7, 154, 2), (7, 82, 2), (10, 6, 2), (7, 83, 2), (10, 7, 2), (14, 2, 3), (8, 24, 2),
    (10, 8, 2), (0, 0, 0), (10, 9, 2), (7, 84, 2), (10, 10, 2), (8, 23, 2), (13, 28, 2), (13, 30, 2), (7, 85, 2),
    (10, 11, 2), (10, 12, 2), (10, 13, 2), (7, 86, 2), (13, 26, 2), (14, 124, 3), (8, 26, 2), (13, 13, 2),
    (13, 17, 2), (13, 21, 2), (7, 87, 2), (14, 2, 15), (14, 2, 14), (14, 2, 18), (14, 2, 25), (14, 2, 19),
    (14, 2, 26), (0, 0, 0), (14, 10, 28), (14, 33, 15), (14, 33, 14), (14, 33, 18), (14, 33, 19), (14, 50, 15),
    (14, 50, 14), (14, 50, 18), (14, 50, 19), (14, 26, 104), (14, 112, 25), (14, 124, 15), (14, 124, 14),
    (14, 124, 18), (14, 124, 25), (14, 124, 19), (8, 28, 2), (14, 124, 33), (14, 159, 15), (14, 159, 14),
    (14, 159, 18), (14, 159, 19), (14, 167, 14), (0, 0, 0), (0, 0, 0), (14, 2, 15), (14, 2, 14), (14, 2, 18),
    (14, 2, 25), (14, 2, 19), (14, 2, 26), (0, 0, 0), (14, 10, 28), (14, 33, 15), (14, 33, 14), (14, 33, 18),
    (14, 33, 19), (14, 50, 15), (14, 50, 14), (14, 50, 18), (14, 50, 19), (14, 26, 104), (14, 112, 25),
    (14, 124, 15), (14, 124, 14), (14, 124, 18), (14, 124, 25), (14, 124, 19), (8, 29, 2), (14, 124, 33),
    (14, 159, 15), (14, 159, 14), (14, 159, 18), (14, 159, 19), (14, 167, 14), (0, 0, 0), (14, 167, 19),
];

/// The weights of the other characters of the Windows ANSI code page.
#[rustfmt::skip]
const OTHER_WEIGHTS: [(char, Weight); 25] = [
    ('\u{160}', (14, 145, 20)), ('\u{161}', (14, 145, 20)), ('\u{178}', (14, 167, 19)), ('\u{17D}', (14, 169, 20)),
    ('\u{17E}', (14, 169, 20)), ('\u{192}', (14, 35, 67)), ('\u{2C6}', (7, 67, 2)), ('\u{2DC}', (7, 93, 2)),
    ('\u{2013}', (6, 137, 2)), ('\u{2014}', (6, 144, 2)), ('\u{2018}', (7, 121, 2)), ('\u{2019}', (7, 122, 2)),
    ('\u{201A}', (7, 123, 2)), ('\u{201C}', (7, 125, 2)), ('\u{201D}', (7, 126, 2)), ('\u{201E}', (7, 127, 2)),
    ('\u{2020}', (11, 37, 2)), ('\u{2021}', (11, 38, 2)), ('\u{2022}', (11, 39, 2)), ('\u{2026}', (10, 16, 2)),
    ('\u{2030}', (11, 44, 12)), ('\u{2039}', (7, 136, 2)), ('\u{203A}', (7, 137, 2)), ('\u{20AC}', (7, 169, 2)),
    ('\u{2122}', (14, 156, 2)),
];

/// The two letters that a letter joins.
fn joined_letters(c: char) -> Option<[char; 2]> {
    Some(match c {
        '\u{C6}' | '\u{E6}' => ['a', 'e'],
        '\u{152}' | '\u{153}' => ['o', 'e'],
        '\u{DE}' | '\u{FE}' => ['t', 'h'],
        '\u{DF}' => ['s', 's'],
        _ => return None,
    })
}

/// A character as it is compared. One without a weight comes after all others, by its number.
struct Element {
    weight: Weight,
    number: u32,
}

impl Element {
    fn of(c: char) -> Element {
        let known = WEIGHTS
            .get(c as usize)
            .copied()
            .or_else(|| OTHER_WEIGHTS.iter().find(|(other, _)| *other == c).map(|(_, weight)| *weight));
        match known {
            Some(weight) => Element { weight, number: 0 },
            None => Element { weight: (UNKNOWN, 0, 0), number: c as u32 },
        }
    }

    fn is_minor(&self) -> bool {
        self.weight.0 == MINOR
    }

    /// What decides before anything else.
    fn primary(&self) -> (u8, u8, u32) {
        (self.weight.0, self.weight.1, self.number)
    }
}

/// The compared characters of `text`.
fn elements(text: &str) -> Vec<Element> {
    let mut out = Vec::with_capacity(text.len());
    for c in text.chars() {
        match joined_letters(c) {
            Some(letters) => out.extend(letters.map(Element::of)),
            None => out.push(Element::of(c)),
        }
    }
    out.retain(|element| element.weight.0 != IGNORED);
    out
}

/// How `left` and `right` compare, ignoring case.
pub fn compare_ignoring_case(left: &str, right: &str) -> Ordering {
    if left.is_empty() || right.is_empty() {
        return left.len().cmp(&right.len());
    }
    let (left, right) = (elements(left), elements(right));
    let (mut l, mut r) = (left.iter().peekable(), right.iter().peekable());
    // The first difference of accents, and the first of the minor characters.
    let (mut accents, mut minor) = (Ordering::Equal, Ordering::Equal);
    while let (Some(&a), Some(&b)) = (l.peek(), r.peek()) {
        match (a.is_minor(), b.is_minor()) {
            (true, true) => {
                minor = minor.then(a.weight.1.cmp(&b.weight.1));
                l.next();
                r.next();
            }
            // Text with a minor character comes after text without it.
            (true, false) => {
                minor = minor.then(Ordering::Greater);
                l.next();
            }
            (false, true) => {
                minor = minor.then(Ordering::Less);
                r.next();
            }
            (false, false) => {
                let primary = a.primary().cmp(&b.primary());
                if primary != Ordering::Equal {
                    return primary;
                }
                accents = accents.then(a.weight.2.cmp(&b.weight.2));
                l.next();
                r.next();
            }
        }
    }
    for (rest, order) in [(l, Ordering::Greater), (r, Ordering::Less)] {
        for element in rest {
            if !element.is_minor() {
                return order;
            }
            minor = minor.then(order);
        }
    }
    accents.then(minor)
}
