//! A tab in a bracketed name is the blanks up to the next tab stop.

mod common;
use common::{body_shapes, parse};

#[test]
fn a_tab_is_kept_as_the_blanks_it_stands_for() {
    // `[` is in column 0, so the tab after `[a` runs from column 2 to column 8.
    let p = parse("Sub S()\n[a\tb] = 1\n[a      b] = 2\nEnd Sub\n");
    assert_eq!(p.found, vec![]);
    assert_eq!(body_shapes(&p), vec!["(= a      b Int(1))", "(= a      b Int(2))"]);
}
