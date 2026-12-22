//! A type-declaration character and an exponent mark belong to the number they follow, also
//! when the number has no value.

mod common;
use common::{offset_of, parse, show};
use vb6_syntax::frontend::ast::ExprNode;

const OVERFLOW: u32 = 0x6;
const EXPECTED: u32 = 0x9c6f;

fn constant(text: &str) -> (Vec<(u32, u32, u32)>, String, u32) {
    let src = format!("Const c = {text}\n");
    let p = parse(&src);
    let mut value = String::new();
    if let ExprNode::Block { stmts } = p.node(p.top[0]) {
        if let ExprNode::DimItem { init: Some(init), .. } = p.node(stmts[0]) {
            if matches!(p.node(*init), ExprNode::Literal { .. }) {
                value = show(&p, *init);
            }
        }
    }
    let at = offset_of(&src, text, 0);
    (p.found, value, at)
}

#[test]
fn a_number_too_large_for_any_type_overflows_whatever_its_suffix() {
    for text in ["1E400", "1E400!", "1E400#", "1E+", "1E-", "1E+!", "1E+#"] {
        let (found, _, at) = constant(text);
        assert_eq!(found, vec![(OVERFLOW, at, text.len() as u32)], "{text}");
    }
}

#[test]
fn a_suffix_that_cannot_follow_an_exponent_makes_the_number_unreadable() {
    for text in ["1E400%", "1E+%", "1E+@", "1E+$"] {
        let (found, _, at) = constant(text);
        assert_eq!(found, vec![(EXPECTED, at, text.len() as u32)], "{text}");
    }
}

#[test]
fn numbers_with_a_value_keep_it() {
    for (text, value) in [
        ("1E3", "Double(1000.0)"),
        ("1E+3!", "Single(1000.0)"),
        ("1.5D-1#", "Double(0.15)"),
        ("1E-400", "Double(0.0)"),
        ("1E-400!", "Single(0.0)"),
        ("7&", "Long(7)"),
    ] {
        let (found, shown, _) = constant(text);
        assert_eq!((found, shown.as_str()), (vec![], value), "{text}");
    }
}
