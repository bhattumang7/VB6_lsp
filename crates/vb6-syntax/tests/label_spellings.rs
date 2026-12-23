//! A line number and a label written as the same number in brackets are one label.

mod common;
use common::{body_shapes, offset_of, parse, Parsed};

fn in_sub(body: &str) -> Parsed {
    parse(&format!("Sub S()\n{body}\nEnd Sub\n"))
}

#[test]
fn a_line_number_in_hexadecimal_has_no_sign() {
    for jump in ["&HFFFF", "&HFFFF&", "65535", "&O177777"] {
        let p = in_sub(&format!("GoTo {jump}\n65535 x = 1"));
        assert_eq!(p.found, vec![], "{jump}");
        assert_eq!(body_shapes(&p), ["(goto line 65535)", "(label line 65535)", "(= x Int(1))"], "{jump}");
    }
    let p = in_sub("&H8000 x = 1\nGoTo 32768");
    assert_eq!(p.found, vec![]);
    assert_eq!(body_shapes(&p), ["(label line 32768)", "(= x Int(1))", "(goto line 32768)"]);
}

#[test]
fn a_jump_finds_the_label_in_the_other_spelling() {
    for (jump, shape) in [
        ("GoTo [10]", "(goto line 10)"),
        ("GoSub [10]", "(gosub line 10)"),
        ("On x GoTo [10], 10", "(on goto x [line 10 line 10])"),
        ("On Error GoTo [10]", "(onerror line 10)"),
        ("Resume [10]", "(resume line 10)"),
    ] {
        let p = in_sub(&format!("{jump}\n10 x = 1"));
        assert_eq!(p.found, vec![], "{jump}");
        assert_eq!(body_shapes(&p), [shape, "(label line 10)", "(= x Int(1))"], "{jump}");
    }
    for (jump, shape) in [
        ("GoTo 10", "(goto name 10)"),
        ("GoTo &HA", "(goto name 10)"),
        ("If x Then 10", "(if x {(goto name 10)} -)"),
        ("On Error GoTo 10", "(onerror name 10)"),
        ("Resume 10", "(resume name 10)"),
    ] {
        let p = in_sub(&format!("{jump}\n[10]: x = 1"));
        assert_eq!(p.found, vec![], "{jump}");
        assert_eq!(body_shapes(&p), [shape, "(label name 10)", "(= x Int(1))"], "{jump}");
    }
}

#[test]
fn only_the_plain_number_is_the_name_of_the_line() {
    for name in ["[010]", "[&HA]", "[10 ]", "[11]"] {
        let src = format!("Sub S()\nGoTo {name}\n10 x = 1\nEnd Sub\n");
        let found = parse(&src).found;
        assert_eq!(found.len(), 1, "{name}: {found:?}");
        assert_eq!((found[0].0, found[0].1), (0x9ca4, offset_of(&src, name, 0)), "{name}");
    }
}

#[test]
fn a_label_defined_in_both_spellings_is_defined_twice() {
    let src = "Sub S()\n10 x = 1\n[10]: x = 2\nEnd Sub\n";
    assert_eq!(parse(src).found, vec![(0x9c9f, offset_of(src, "[10]", 0), 4)]);
}

#[test]
fn each_procedure_has_its_own_labels() {
    let src = "Sub S()\n10 x = 1\nEnd Sub\nSub T()\nGoTo [10]\nEnd Sub\n";
    assert_eq!(parse(src).found, vec![(0x9ca4, offset_of(src, "[10]", 0), 4)]);
}
