//! The word of a built-in function cannot begin a line of a module: it is a name that is wrong.

mod common;
use common::{offset_of, parse};

const EXPECTED: u32 = 0x9c6f;
const SYNTAX: u32 = 0x9c70;

#[test]
fn at_module_level_an_identifier_is_expected() {
    for word in ["Abs", "Int", "Fix", "Sgn", "Len", "LenB", "LBound", "UBound", "CLng", "CStr", "CVErr"] {
        let src = format!("Dim a\n{word} a\n");
        let p = parse(&src);
        assert_eq!(p.found, vec![(EXPECTED, offset_of(&src, word, 0), word.len() as u32)], "{word}");
        assert_eq!(p.messages, vec!["Expected: identifier"], "{word}");
    }
}

#[test]
fn another_word_that_begins_nothing_is_no_name() {
    let p = parse("Dim a\nThen a\n");
    assert_eq!(p.messages, vec!["Expected: line number or label or statement or end of statement"]);
}

#[test]
fn in_a_procedure_it_is_a_syntax_error() {
    let src = "Sub S()\nAbs a\nEnd Sub\n";
    assert_eq!(parse(src).found, vec![(SYNTAX, offset_of(src, "Abs", 0), 3)]);
}
