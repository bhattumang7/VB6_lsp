//! Which characters are blanks, digits and letters in the text of a date.

use vb6_syntax::frontend::date_text::date_in_text;
use vb6_syntax::frontend::scanner::{Scanner, ScannerContext};
use vb6_syntax::frontend::token::{Kw, Lit, TokenKind};

const ENGLISH: u32 = 0x0409;
const JAPANESE: u32 = 0x0411;
const KOREAN: u32 = 0x0412;

const JAN_2_2000: f64 = 36527.0;
const THREE_OH_FOUR: f64 = (3 * 60 + 4) as f64 * 60.0 / 86400.0;

/// The first token of `src` in a module of the language `lcid`, with the bytes it takes.
fn first(lcid: u32, src: &[u8]) -> (TokenKind, Option<Lit>, u32) {
    let mut ctx = ScannerContext::new(1, 1, lcid);
    ctx.intern_keywords();
    let token = Scanner::new(&mut ctx, src).next_token();
    (token.kind, token.lit, token.span.len)
}

fn is_date(lcid: u32, src: &[u8], serial: f64) {
    assert_eq!(first(lcid, src), (TokenKind::DateLit, Some(Lit::Date(serial)), src.len() as u32), "{src:x?}");
}

fn is_no_date(lcid: u32, src: &[u8]) {
    assert_eq!(first(lcid, src), (TokenKind::Kw(Kw::Hash), None, 1), "{src:x?}");
}

#[test]
fn a_no_break_space_is_a_blank() {
    is_date(ENGLISH, b"#1/2/2000\xa03:04#", JAN_2_2000 + THREE_OH_FOUR);
    is_date(ENGLISH, b"#\xa01\xa0/\xa02/2000\xa0#", JAN_2_2000);
    is_date(ENGLISH, b"#2\xa0Jan\xa02000#", JAN_2_2000);
}

#[test]
fn the_control_characters_from_tab_to_carriage_return_are_blanks() {
    for blank in ['\t', '\n', '\u{b}', '\u{c}', '\r', ' ', '\u{a0}'] {
        for text in [format!("1/2/2000{blank}3:04"), format!("{blank}1{blank}2{blank}2000{blank}3:04{blank}")] {
            assert_eq!(date_in_text(&text), Some(JAN_2_2000 + THREE_OH_FOUR), "{text:?}");
        }
    }
}

#[test]
fn other_control_characters_have_no_place_in_a_date() {
    for c in ['\0', '\u{1}', '\u{8}', '\u{e}', '\u{19}', '\u{1f}', '\u{7f}'] {
        for text in [format!("1/2/2000{c}"), format!("{c}1/2/2000"), format!("1/2{c}/2000")] {
            assert_eq!(date_in_text(&text), None, "{text:?}");
        }
    }
}

#[test]
fn an_accented_letter_is_part_of_a_word() {
    is_date(ENGLISH, b"#AM\xe9 3:04#", THREE_OH_FOUR);
    // The last byte of the code page is a letter as well.
    is_date(ENGLISH, b"#AM\xff 3:04#", THREE_OH_FOUR);
    // Letters follow the A, so it is no designator.
    is_no_date(ENGLISH, b"#A\xe9 3:04#");
    is_no_date(ENGLISH, b"#3:04 A\xe9#");
    is_no_date(ENGLISH, b"#M\xe4r 1 2000#");
    is_no_date(ENGLISH, b"#\xe9 3:04#");
}

#[test]
fn an_accent_that_stands_alone_is_no_letter() {
    is_no_date(ENGLISH, b"#AM\x88 3:04#");
    is_no_date(ENGLISH, b"#Jan\x88 1 2000#");
}

#[test]
fn a_raised_digit_is_a_digit_that_no_number_can_hold() {
    for raised in [b"#AM\xb2 3:04#", b"#AM\xb3 3:04#", b"#AM\xb9 3:04#"] {
        is_date(ENGLISH, raised, THREE_OH_FOUR);
    }
    is_date(ENGLISH, b"#A\xb2 3:04#", THREE_OH_FOUR);
    for text in [&b"#3\xb2:04#"[..], b"#\xb2:04#", b"#1/\xb2/2000#", b"#AM \xb2:04#", b"#Jan\xb2 1 2000#"] {
        is_no_date(ENGLISH, text);
    }
}

#[test]
fn the_raised_a_is_a_letter_but_not_the_a_of_a_designator() {
    is_no_date(ENGLISH, b"#\xaaM 3:04#");
    is_no_date(ENGLISH, b"#3:04 \xaa#");
    is_date(ENGLISH, b"#AM\xaa 3:04#", THREE_OH_FOUR);
}

#[test]
fn half_width_katakana_letters_are_letters_and_its_punctuation_is_not() {
    is_date(JAPANESE, b"#AM\xb1 3:04#", THREE_OH_FOUR);
    is_date(JAPANESE, b"#AM\xa6 3:04#", THREE_OH_FOUR);
    is_date(JAPANESE, b"#AM\xdf 3:04#", THREE_OH_FOUR);
    for punctuation in [b"#AM\xa1 3:04#", b"#AM\xa4 3:04#", b"#AM\xa5 3:04#"] {
        is_no_date(JAPANESE, punctuation);
    }
    // In a Western module the same bytes are a sign and a letter.
    is_no_date(ENGLISH, b"#AM\xb1 3:04#");
    is_date(ENGLISH, b"#AM\xdf 3:04#", THREE_OH_FOUR);
}

#[test]
fn the_single_bytes_of_a_double_byte_code_page_that_name_nothing_are_no_letters() {
    is_date(JAPANESE, b"#1/2/2000\xa03:04#", JAN_2_2000 + THREE_OH_FOUR);
    is_no_date(JAPANESE, b"#AM\xff 3:04#");
    is_no_date(KOREAN, b"#AM\xff 3:04#");
    is_no_date(KOREAN, b"#AM\x80 3:04#");
}
