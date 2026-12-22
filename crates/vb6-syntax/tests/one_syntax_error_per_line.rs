//! The reading of a logical line stops at its first syntax error.

mod common;
use common::{offset_of, parse};

const EXPECTED: u32 = 0x9c6f;

#[test]
fn only_the_first_syntax_error_of_a_line_is_reported() {
    let src = "Const a = 1 +* 2 )\nConst b = * 3 +\n";
    let p = parse(src);
    assert_eq!(p.found, vec![(EXPECTED, offset_of(src, "*", 0), 1), (EXPECTED, offset_of(src, "*", 1), 1)]);
}

#[test]
fn a_continued_line_is_one_line() {
    let src = "Const a = 1 +* _\n 2 )\n";
    let p = parse(src);
    assert_eq!(p.found, vec![(EXPECTED, offset_of(src, "*", 0), 1)]);
}

#[test]
fn a_number_that_overflows_stops_the_line_too() {
    let src = "Const a = 1E400&\n";
    assert_eq!(parse(src).found, vec![(6, offset_of(src, "1E400", 0), 5)]);
}

#[test]
fn an_error_of_another_kind_does_not_hide_a_syntax_error() {
    // The name is declared twice, and the second line does not read.
    let src = "Dim a\nDim a +\n";
    let codes: Vec<u32> = parse(src).found.iter().map(|d| d.0).collect();
    assert!(codes.contains(&EXPECTED), "{codes:x?}");
}
