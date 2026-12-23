//! The number that text stands for, read for each of the types it can be converted to.

use vb6_syntax::frontend::number_in_text::{
    text_to_boolean, text_to_byte, text_to_currency, text_to_double, text_to_integer, text_to_long, text_to_single,
    TextNumberError::{self, Overflow, TypeMismatch},
};

/// Reads every text with `read` and compares the results.
fn check<T: PartialEq + std::fmt::Debug>(read: fn(&str) -> Result<T, TextNumberError>, cases: &[(&str, Result<T, TextNumberError>)]) {
    for (text, want) in cases {
        assert_eq!(read(text), *want, "{text:?}");
    }
}

#[test]
fn signs_brackets_and_dollar_signs_stand_around_a_number_in_any_order() {
    check(text_to_double, &[
        ("7", Ok(7.0)),
        ("+7", Ok(7.0)),
        ("-7", Ok(-7.0)),
        ("7+", Ok(7.0)),
        ("7-", Ok(-7.0)),
        ("(7)", Ok(-7.0)),
        ("$7", Ok(7.0)),
        ("7$", Ok(7.0)),
        ("-$7", Ok(-7.0)),
        ("$-7", Ok(-7.0)),
        ("$7-", Ok(-7.0)),
        ("7$-", Ok(-7.0)),
        ("7-$", Ok(-7.0)),
        ("$(7)", Ok(-7.0)),
        ("($7)", Ok(-7.0)),
        ("(7$)", Ok(-7.0)),
        ("(7)$", Ok(-7.0)),
        // Only before the number is a second dollar sign refused.
        ("$7$", Ok(7.0)),
        ("7$$", Ok(7.0)),
        (" \t( $ 7 , ) \r\n", Err(TypeMismatch)),
        (" \t( $ 7, ) \r\n", Ok(-7.0)),
        ("- 7", Ok(-7.0)),
        ("7 -", Ok(-7.0)),
        ("\u{ff04}7", Ok(7.0)),
        ("7\u{ff04}", Ok(7.0)),
        ("\u{2052}7", Ok(7.0)),
    ]);
    for text in [
        "$$7", "$-$7", "--7", "+-7", "7--", "7-+", "-7-", "+7-", "-(7)", "(-7)", "(7-)", "(7)-", "-7+", "((7))", "(7", "7)",
        "(7))", ")7(", "$", "-", "(", "()", "", " ", "7%", "7&", "7!", "7#", "7@", "\u{20ac}7", "\u{a3}7", "\u{ff17}",
    ] {
        assert_eq!(text_to_double(text), Err(TypeMismatch), "{text:?}");
    }
}

#[test]
fn commas_and_a_point_stand_among_the_digits() {
    check(text_to_double, &[
        ("1,000", Ok(1000.0)),
        ("1,,0,", Ok(10.0)),
        ("0,1", Ok(1.0)),
        ("0,0.0,5", Ok(0.05)),
        ("1,.5", Ok(1.5)),
        ("1.,5", Ok(1.5)),
        ("1.2,5,", Ok(1.25)),
        ("1,E2", Ok(100.0)),
        ("1.", Ok(1.0)),
        ("1.E2", Ok(100.0)),
        ("-1.", Ok(-1.0)),
        (".5", Ok(0.5)),
        ("-.5", Ok(-0.5)),
        ("007", Ok(7.0)),
    ]);
    for text in [",1", "-,1", ".", ".,5", ". 5", ".E1", "1.2.3", "1..2", "1 000", "1_0"] {
        assert_eq!(text_to_double(text), Err(TypeMismatch), "{text:?}");
    }
}

#[test]
fn an_exponent_is_a_letter_and_digits_with_a_sign_between() {
    check(text_to_double, &[
        ("1e2", Ok(100.0)),
        ("1E2", Ok(100.0)),
        ("1d2", Ok(100.0)),
        ("1D2", Ok(100.0)),
        ("1E+2", Ok(100.0)),
        ("1E-2", Ok(0.01)),
        ("1E2-", Ok(-100.0)),
        ("(1E2)", Ok(-100.0)),
        ("1E2 $", Ok(100.0)),
        ("1E-400", Ok(0.0)),
        ("1E400", Err(Overflow)),
        ("-1E400", Err(Overflow)),
        ("0E400", Ok(0.0)),
        ("1.7976931348623157E308", Ok(f64::MAX)),
    ]);
    for text in ["1E", "1E+", "1E-", "1 E2", "1E 2", "1E+ 2", "1E2.5", "1E2,", "1E2E3", "1E--2", "E2", "1F2"] {
        assert_eq!(text_to_double(text), Err(TypeMismatch), "{text:?}");
    }
}

#[test]
fn an_exponent_of_too_many_digits_makes_the_text_no_number() {
    check(text_to_double, &[
        // The digits before the last may give 107374181 at most.
        ("1E1073741819", Err(Overflow)),
        ("1E-1073741819", Ok(0.0)),
        ("0E1073741819", Ok(0.0)),
        ("1E1073741820", Err(TypeMismatch)),
        ("1E-1073741820", Err(TypeMismatch)),
        ("0E1073741820", Err(TypeMismatch)),
        ("1E999999999", Err(Overflow)),
        ("1E9999999999", Err(TypeMismatch)),
        ("1E00000000000000000002", Ok(100.0)),
    ]);
    check(text_to_long, &[("1E-1073741819", Ok(0)), ("1E-1073741820", Err(TypeMismatch))]);
    check(text_to_integer, &[("1E1073741819", Err(Overflow)), ("1E1073741820", Err(TypeMismatch))]);
    check(text_to_currency, &[("1E1073741819", Err(Overflow)), ("1E1073741820", Err(TypeMismatch))]);
    check(text_to_single, &[("1E1073741819", Err(Overflow)), ("1E1073741820", Err(TypeMismatch))]);
}

#[test]
fn every_blank_character_may_stand_around_a_number() {
    for blank in "\t\n\u{b}\u{c}\r \u{85}\u{a0}\u{1680}\u{180e}\u{2000}\u{2007}\u{200a}\u{2028}\u{2029}\u{202f}\u{205f}\u{3000}".chars() {
        assert_eq!(text_to_double(&format!("{blank}-{blank}7{blank}")), Ok(-7.0), "{blank:?}");
        assert_eq!(text_to_long(&format!("{blank}&H7{blank}")), Ok(7), "{blank:?}");
        assert_eq!(text_to_double(&format!("7{blank}7")), Err(TypeMismatch), "{blank:?}");
    }
    for other in ['\u{1f}', '\u{200b}', '\u{feff}', '\u{ad}', '\u{1}'] {
        assert_eq!(text_to_double(&format!("7{other}")), Err(TypeMismatch), "{other:?}");
    }
}

#[test]
fn text_ends_at_a_nul_character() {
    check(text_to_double, &[
        ("7\0x", Ok(7.0)),
        ("-7 \0", Ok(-7.0)),
        ("&H1F\0G", Ok(31.0)),
        ("1E2\x005", Ok(100.0)),
        ("\x007", Err(TypeMismatch)),
        ("(7\0)", Err(TypeMismatch)),
        ("1E\x002", Err(TypeMismatch)),
    ]);
    check(text_to_boolean, &[("True\0x", Ok(true)), ("#FALSE#\0", Ok(false)), ("0\x001", Ok(false))]);
}

#[test]
fn hexadecimal_and_octal_text_as_a_double() {
    check(text_to_double, &[
        ("&H1f", Ok(31.0)),
        ("&h1F", Ok(31.0)),
        ("&O17", Ok(15.0)),
        ("&o17", Ok(15.0)),
        ("&17", Ok(15.0)),
        ("&0", Ok(0.0)),
        ("&H000000000000000000000000", Ok(0.0)),
        (" &H1F ", Ok(31.0)),
        ("&HFFFF", Ok(65_535.0)),
        ("&H7FFFFFFF", Ok(2_147_483_647.0)),
        ("&H80000000", Ok(-2_147_483_648.0)),
        ("&HFFFFFFFF", Ok(-1.0)),
        ("&H100000000", Ok(4_294_967_296.0)),
        ("&H7FFFFFFFFFFFFFFF", Ok(9_223_372_036_854_775_808.0)),
        ("&H8000000000000000", Ok(-9_223_372_036_854_775_808.0)),
        ("&HFFFFFFFFFFFFFFFF", Ok(-1.0)),
        ("&H000FFFFFFFFFFFFFFFF", Ok(-1.0)),
        ("&H10000000000000000", Err(Overflow)),
        ("&HFFFFFFFFFFFFFFFFFFFF", Err(Overflow)),
        ("&H100000000000000000000", Err(TypeMismatch)),
        ("&O77777777777777777777", Ok(1_152_921_504_606_846_976.0)),
        ("&O100000000000000000000", Err(TypeMismatch)),
    ]);
    for text in [
        "&", "&H", "&O", "& ", "&H ", "&HG", "&H1G", "&8", "&O8", "&O18", "& H1", "&H 1", "&H1 1", "&&H1", "&H1&", "&H1%", "&H1.5",
        "&H1,0", "-&H1", "&H-1", "&H1-", "(&H1)", "$&H1", "&H1$",
    ] {
        assert_eq!(text_to_double(text), Err(TypeMismatch), "{text:?}");
    }
}

#[test]
fn hexadecimal_and_octal_text_as_a_whole_number() {
    check(text_to_integer, &[
        ("&H7FFF", Ok(32_767)),
        ("&H8000", Ok(-32_768)),
        ("&HFFFF", Ok(-1)),
        ("&O177777", Ok(-1)),
        ("&H10000", Err(Overflow)),
        ("&HFFFF7FFF", Err(Overflow)),
        ("&HFFFF8000", Ok(-32_768)),
        ("&HFFFFFFFF", Ok(-1)),
        // Past 32 bits only the lowest 16 count.
        ("&H100000000", Ok(0)),
        ("&H100012345", Ok(9_029)),
        ("&HFFFFFFFFFFFF", Ok(-1)),
        ("&H1000000000000", Err(TypeMismatch)),
        ("&O777777777777", Ok(-1)),
        ("&O1000000000000", Err(TypeMismatch)),
    ]);
    check(text_to_byte, &[
        ("&HFF", Ok(255)),
        ("&H100", Err(Overflow)),
        ("&HFFFF", Err(Overflow)),
        ("&H1000000FF", Ok(255)),
        ("&H100000100", Err(Overflow)),
        ("&H1000000000000", Err(TypeMismatch)),
    ]);
    check(text_to_long, &[
        ("&HFFFF", Ok(65_535)),
        ("&H80000000", Ok(i32::MIN)),
        ("&HFFFFFFFF", Ok(-1)),
        ("&H100000000", Err(Overflow)),
        ("&HFFFFFFFFFFF", Err(Overflow)),
        ("&H100000000000", Err(TypeMismatch)),
        ("&O37777777777", Ok(-1)),
        ("&O40000000000", Err(Overflow)),
        ("&O100000000000", Err(TypeMismatch)),
    ]);
}

#[test]
fn hexadecimal_and_octal_text_as_a_single_or_a_currency() {
    check(text_to_single, &[
        ("&HFFFF", Ok(65_535.0)),
        ("&HFFFFFFFF", Ok(-1.0)),
        ("&HFFFFFFFFFFFF", Ok(281_474_976_710_656.0)),
        ("&H1000000000000", Err(TypeMismatch)),
    ]);
    check(text_to_currency, &[
        ("&HFFFF", Ok(655_350_000)),
        ("&HFFFFFFFF", Ok(-10_000)),
        ("&HFFFFFFFFFFFF", Ok(2_814_749_767_106_550_000)),
        ("&H7FFFFFFFFFFFFFF", Err(Overflow)),
        // Fifteen digits are the most, whatever their value.
        ("&O100000000000000", Ok(43_980_465_111_040_000)),
        ("&O1000000000000000", Err(Overflow)),
        ("&HFFFFFFFFFFFFFFFF", Err(Overflow)),
        ("&HFFFFFFFFFFFFFFFFFFFFF", Err(Overflow)),
        ("&H1000000000000000000000", Err(TypeMismatch)),
        ("&O777777777777777777777", Err(Overflow)),
        ("&O1000000000000000000000", Err(TypeMismatch)),
    ]);
}

#[test]
fn whole_numbers_round_the_written_digits_half_to_even() {
    let cases: [(&str, i16); 12] = [
        ("0.5", 0),
        ("1.5", 2),
        ("2.5", 2),
        ("25E-1", 2),
        (".05", 0),
        (".6", 1),
        ("2.50000000001", 3),
        // Digits that are not kept still tell a half from more than a half.
        ("2.50000000000000000001", 3),
        ("2.49999999999999999999", 2),
        ("-2.5", -2),
        ("(2.6)", -3),
        ("-0.4", 0),
    ];
    for (text, want) in cases {
        assert_eq!(text_to_integer(text), Ok(want), "{text}");
        assert_eq!(text_to_long(text), Ok(i32::from(want)), "{text}");
    }
}

#[test]
fn whole_numbers_end_where_their_type_does() {
    check(text_to_integer, &[
        ("32767.4999", Ok(32_767)),
        ("32767.5", Err(Overflow)),
        ("-32768.5", Ok(-32_768)),
        ("-32768.6", Err(Overflow)),
        ("123456789012345678901234567890", Err(Overflow)),
        // A zero has a value while no more than twenty digits stand before its point.
        ("0E19", Ok(0)),
        ("0E20", Err(Overflow)),
        ("0.00E21", Ok(0)),
        ("0.00E22", Err(Overflow)),
    ]);
    check(text_to_long, &[
        ("2147483647", Ok(i32::MAX)),
        ("2147483647.4", Ok(i32::MAX)),
        ("2147483647.5", Err(Overflow)),
        ("-2147483648", Ok(i32::MIN)),
        ("-2147483648.5", Ok(i32::MIN)),
        ("-2147483648.51", Err(Overflow)),
        ("3000000000", Err(Overflow)),
        ("0E9", Ok(0)),
        ("0E10", Err(Overflow)),
        ("0.0E11", Err(Overflow)),
        ("0.0E10", Ok(0)),
    ]);
    check(text_to_byte, &[
        ("255.4", Ok(255)),
        ("255.5", Err(Overflow)),
        ("-0.5", Ok(0)),
        ("-0.6", Err(Overflow)),
        ("-1", Err(Overflow)),
        ("40000", Err(Overflow)),
        ("x", Err(TypeMismatch)),
    ]);
}

#[test]
fn a_single_is_read_from_twelve_digits_and_ends_at_the_largest_single() {
    check(text_to_single, &[
        ("0.1", Ok(0.1)),
        ("-0.1", Ok(-0.1)),
        // The thirteenth digit and those after it would make it 16777218.
        ("16777217.0000001", Ok(16_777_216.0)),
        ("16777217.001", Ok(16_777_218.0)),
        ("1E-60", Ok(0.0)),
        ("3.40282356E38", Ok(f32::MAX)),
        ("-3.40282356E38", Ok(-f32::MAX)),
        ("3.40282357E38", Err(Overflow)),
        ("-3.40282357E38", Err(Overflow)),
        ("1E400", Err(Overflow)),
        ("x", Err(TypeMismatch)),
    ]);
}

#[test]
fn a_negative_zero_keeps_its_sign_as_a_floating_number() {
    assert_eq!(text_to_double("-0").map(f64::to_bits), Ok((-0.0f64).to_bits()));
    assert_eq!(text_to_double("0-").map(f64::to_bits), Ok((-0.0f64).to_bits()));
    assert_eq!(text_to_double("0").map(f64::to_bits), Ok(0));
    assert_eq!(text_to_single("(0)").map(f32::to_bits), Ok((-0.0f32).to_bits()));
}

#[test]
fn a_currency_is_exact_to_four_decimals() {
    check(text_to_currency, &[
        ("1.5", Ok(15_000)),
        ("$1,234.56", Ok(12_345_600)),
        ("0.00005", Ok(0)),
        ("0.00015", Ok(2)),
        ("0.00005000000000000000000001", Ok(1)),
        ("-0.00015", Ok(-2)),
        ("922337203685477.5807", Ok(i64::MAX)),
        ("922337203685477.5808", Err(Overflow)),
        ("-922337203685477.5808", Ok(i64::MIN)),
        ("(922337203685477.5808)", Ok(i64::MIN)),
        ("-922337203685477.58085", Ok(i64::MIN)),
        ("-922337203685477.5809", Err(Overflow)),
        ("0E14", Ok(0)),
        ("0E15", Err(Overflow)),
        ("x", Err(TypeMismatch)),
    ]);
}

#[test]
fn a_boolean_is_a_word_or_a_number() {
    check(text_to_boolean, &[
        ("True", Ok(true)),
        ("tRUE", Ok(true)),
        ("False", Ok(false)),
        ("fALSE", Ok(false)),
        ("#TRUE#", Ok(true)),
        ("#FALSE#", Ok(false)),
        ("#True#", Err(TypeMismatch)),
        ("#false#", Err(TypeMismatch)),
        (" True", Err(TypeMismatch)),
        ("False ", Err(TypeMismatch)),
        ("", Err(TypeMismatch)),
        ("0", Ok(false)),
        ("-0", Ok(false)),
        ("1E-400", Ok(false)),
        ("0.5", Ok(true)),
        (" ($1) ", Ok(true)),
        ("&HFFFF", Ok(true)),
        ("&H0", Ok(false)),
        ("1E400", Err(Overflow)),
    ]);
}
