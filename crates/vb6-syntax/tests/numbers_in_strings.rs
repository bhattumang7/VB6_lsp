//! A string used as a number has the value the same number has as a literal, in constants and in
//! conditional compilation.

mod common;
use common::parse;
use vb6_syntax::frontend::ast::ExprNode;

const OVERFLOW: u32 = 6;
const DIVISION_BY_ZERO: u32 = 11;
const TYPE_MISMATCH: u32 = 13;

/// Numbers whose Double is not the nearest one.
const NUMBERS: [&str; 4] = ["0.00000491", "0.000516164", "853847531.414756", "23446549234750181E-237"];

#[test]
fn a_string_in_a_constant_equals_the_literal() {
    for number in NUMBERS {
        // A comparison that holds is -1; one that does not is 0 and cannot divide.
        let p = parse(&format!("Const c = 1 / (\"{number}\" * 1 = {number})\n"));
        assert_eq!(p.found, vec![], "{number}");
    }
    let p = parse("Const c = 1 / (\"0.5\" * 1 = 0.25)\n");
    assert_eq!(p.found.iter().map(|f| f.0).collect::<Vec<_>>(), vec![DIVISION_BY_ZERO]);
}

#[test]
fn a_string_in_a_directive_equals_the_literal() {
    for (sign, number) in NUMBERS.iter().flat_map(|n| [("", n), ("-", n), ("+", n)]) {
        let p = parse(&format!("#If \"{sign}{number}\" * 1 = {sign}{number} Then\nDim same\n#Else\nDim other\n#End If\n"));
        assert_eq!(p.found, vec![], "{sign}{number}");
        assert_eq!(p.top.len(), 1, "{sign}{number}");
        let ExprNode::Block { stmts } = p.node(p.top[0]) else { panic!("not a declaration") };
        assert_eq!(stmts.len(), 1);
        assert_eq!(p.show(stmts[0]), "(item same bounds=- type=- init=-)", "{sign}{number}");
    }
}

#[test]
fn a_string_whose_exponent_has_too_many_digits_is_no_number() {
    let codes = |number: &str| parse(&format!("Const c = \"{number}\" * 1\n")).found.iter().map(|f| f.0).collect::<Vec<_>>();
    assert_eq!(codes("1E-400"), Vec::<u32>::new());
    assert_eq!(codes("1E400"), vec![OVERFLOW]);
    assert_eq!(codes("1E-9999999999999"), vec![TYPE_MISMATCH]);
    assert_eq!(codes("1E9999999999999"), vec![TYPE_MISMATCH]);
}
