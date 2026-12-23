//! Number literals with many digits or extreme exponents: which have a value, and which value.

mod common;
use common::{offset_of, parse};
use vb6_syntax::frontend::ast::{AstLit, ExprNode};

const OVERFLOW: u32 = 0x6;
const EXPECTED: u32 = 0x9c6f;
const SYNTAX_ERROR: u32 = 0x9c70;

/// The literal that `text` is as the value of an assignment, which must parse without an error.
fn literal(text: &str) -> AstLit {
    let p = parse(&format!("Sub S()\nx = {text}\nEnd Sub\n"));
    assert_eq!(p.found, vec![], "{text}");
    let body = p.proc_body(0);
    assert_eq!(body.len(), 1, "{text}");
    let ExprNode::Assign { target, value } = p.node(body[0]) else { panic!("{text}: not an assignment") };
    assert_eq!(p.show(*target), "x", "{text}");
    let ExprNode::Literal { lit } = p.node(*value) else { panic!("{text}: not a literal") };
    lit.clone()
}

/// The errors for `text` as the value of a constant outside and inside a procedure.
fn errors(text: &str) -> [Vec<(u32, u32, u32)>; 2] {
    [format!("Const c = {text}\n"), format!("Sub S()\nx = {text}\nEnd Sub\n")].map(|src| {
        let at = offset_of(&src, text, 0);
        parse(&src).found.into_iter().map(|(code, start, len)| (code, start - at, len)).collect()
    })
}

fn assert_currency(text: &str, units: i64) {
    assert_eq!(literal(text), AstLit::Currency(units), "{text}");
}

fn assert_double(text: &str, bits: u64) {
    match literal(text) {
        AstLit::Double(value) => assert_eq!(value.to_bits(), bits, "{text}: {:#x}", value.to_bits()),
        other => panic!("{text}: {other:?}"),
    }
}

#[test]
fn a_currency_too_small_to_hold_is_zero() {
    for text in ["1E-43@", "1E-50@", "9.99E-400@", "1E-1073741819@", "123456789012345678901E-60@"] {
        assert_currency(text, 0);
    }
    assert_currency(&format!("0.{}@", "0".repeat(50)), 0);
    assert_currency(&format!("0.{}1@", "0".repeat(50)), 0);
}

#[test]
fn a_currency_keeps_its_value_however_many_digits_it_has() {
    let zeros = "0".repeat(50);
    assert_currency(&format!("1.{zeros}1@"), 10_000);
    assert_currency(&format!("{zeros}12.5@"), 125_000);
    assert_currency(&format!("1.5{zeros}@"), 15_000);
    assert_currency(&format!("922337203685477.5807{zeros}@"), i64::MAX);
}

#[test]
fn a_currency_rounds_halves_to_even_and_counts_the_digits_left_out() {
    assert_currency("0.00005@", 0);
    assert_currency("0.00015@", 2);
    assert_currency("0.00025@", 2);
    assert_currency("0.00025000000000000001@", 3);
    // The last digit is far beyond those kept, and still makes this more than a half.
    assert_currency(&format!("0.00025{}1@", "0".repeat(50)), 3);
    assert_currency("12345678901234.00005@", 123_456_789_012_340_000);
    assert_currency("12345678901234.00015@", 123_456_789_012_340_002);
}

#[test]
fn a_currency_has_at_most_fifteen_digits_before_its_point_even_when_it_is_zero() {
    assert_currency("0E14@", 0);
    for text in ["0E15@", "0E20@", "0E50@", "1E15@", "922337203685477.5808@", "1E-9999999999999@"] {
        let len = text.len() as u32;
        assert_eq!(errors(text), [vec![(EXPECTED, 0, len)], vec![(SYNTAX_ERROR, 0, len)]], "{text}");
    }
}

#[test]
fn an_exponent_of_too_many_digits_overflows_whatever_the_number() {
    for text in ["1E-9999999999999", "0E9999999999", "0E-9999999999", "1E-1073741820", "0E1073741820", "1E-9999999999999!", "1D-9999999999999#"] {
        let len = text.len() as u32;
        assert_eq!(errors(text), [vec![(OVERFLOW, 0, len)], vec![(SYNTAX_ERROR, 0, len)]], "{text}");
    }
}

#[test]
fn an_exponent_that_can_be_read_gives_zero_when_the_number_is_too_small() {
    // 107374181 may be followed by one more digit, 107374182 may not.
    assert_double("1E-1073741819", 0);
    assert_double("0E1073741819", 0);
    assert_double("1E-0000000000000000400", 0);
    assert_double("0E400", 0);
    assert_eq!(literal("1E-1073741819!"), AstLit::Single(0.0));
}

#[test]
fn some_doubles_differ_in_the_last_bit_from_the_nearest_one() {
    for (text, bits) in [
        ("0.00000491", 0x3ed4_9812_85e9_8e7a_u64),
        ("491E-8", 0x3ed4_9812_85e9_8e7a),
        ("0.000516164", 0x3f40_e9e5_bfeb_7084),
        ("0.408850302531616", 0x3fda_2a9a_7595_4fd2),
        ("853847531.414756", 0x41c9_7256_f5b5_16ba),
        // More than fifteen digits.
        ("534076766292985.34375", 0x42fe_5bd6_ff00_bf95),
        ("346683785000136489E155", 0x63c1_f119_c3e9_5d9d),
        ("23446549234750181E-237", 0x1220_f35c_37a1_f020),
        // More digits than are kept.
        ("18536513973993562177794.3", 0x448f_66ee_7605_7ef5),
    ] {
        assert_ne!(text.parse::<f64>().unwrap().to_bits(), bits, "{text} no longer tells the two apart");
        assert_double(text, bits);
    }
}

#[test]
fn other_doubles_are_the_nearest_ones_up_to_the_ends_of_the_range() {
    for (text, bits) in [
        ("0.1", 0x3fb9_9999_9999_999a_u64),
        ("3.14159265358979", 0x4009_21fb_5444_2d11),
        ("99999999999999999999", 0x4415_af1d_78b5_8c40),
        ("1.7976931348623157E308", 0x7fef_ffff_ffff_ffff),
        ("2.2250738585072014E-308", 0x0010_0000_0000_0000),
        ("5E-324", 1),
        ("2.5E-324", 1),
        ("2.4E-324", 0),
        ("0.0", 0),
    ] {
        assert_double(text, bits);
    }
    let len = "1.7976931348623159E308".len() as u32;
    assert_eq!(errors("1.7976931348623159E308"), [vec![(OVERFLOW, 0, len)], vec![(SYNTAX_ERROR, 0, len)]]);
}
