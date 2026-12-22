//! `Option Base` takes the value 0 or 1; the size the whole number is written with (`1&`,
//! `&H1&`) does not matter.

mod common;
use common::{offset_of, parse};

#[test]
fn a_long_zero_or_one_is_a_base() {
    for (text, tree) in [
        ("1&", "(OptionBase 1)"),
        ("0&", "(OptionBase 0)"),
        ("&H1&", "(OptionBase 1)"),
        ("&O1&", "(OptionBase 1)"),
        ("&H0&", "(OptionBase 0)"),
    ] {
        let p = parse(&format!("Option Base {text}\n"));
        assert_eq!(p.found, vec![], "{text}");
        assert_eq!(p.top.len(), 1, "{text}");
        assert_eq!(p.show(p.top[0]), tree, "{text}");
    }
}

#[test]
fn any_other_value_is_still_refused() {
    for text in ["2&", "-1", "1!", "1#", "1@", "\"1\""] {
        let src = format!("Option Base {text}\n");
        let p = parse(&src);
        assert_eq!(p.found.first().map(|d| (d.0, d.1)), Some((0x9c6f, offset_of(&src, text, 0))), "{text}");
    }
}
