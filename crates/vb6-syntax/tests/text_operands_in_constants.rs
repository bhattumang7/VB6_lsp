//! Text used as a number, a Boolean or a Date in constant expressions: each operator and each
//! declared type decides how the text is read.

mod common;
use common::parse;
use vb6_syntax::frontend::const_value::{BinaryOp, CompareMode, ConstValue as V, EvalError as E, Operand, TargetType as T};
use BinaryOp::*;

fn s(text: &str) -> V {
    V::Str(text.to_string())
}

fn operand(value: V, variant: bool) -> Operand {
    Operand { value, variant }
}

/// The operator applied to operands of fixed types.
fn typed(op: BinaryOp, l: V, r: V) -> Result<V, E> {
    Operand::binary(op, &operand(l, false), &operand(r, false), CompareMode::Binary).map(|o| o.value)
}

/// The operator applied to operands held in Variants.
fn held(op: BinaryOp, l: V, r: V) -> Result<V, E> {
    Operand::binary(op, &operand(l, true), &operand(r, true), CompareMode::Binary).map(|o| o.value)
}

#[test]
fn each_type_reads_text_by_itself() {
    let wide = "&HFFFFFFFFFFFFFFFF";
    for (text, target, want) in [
        ("&HFFFF", T::Integer, Ok(V::Integer(-1))),
        ("&HFFFF", T::Long, Ok(V::Long(65_535))),
        ("&HFFFF", T::Double, Ok(V::Double(65_535.0))),
        ("&HFFFF", T::Single, Ok(V::Single(65_535.0))),
        ("&HFFFF", T::Currency, Ok(V::Currency(655_350_000))),
        ("&HFFFF", T::Byte, Err(E::Overflow)),
        ("&HFFFF", T::Boolean, Ok(V::Boolean(true))),
        ("&HFFFF", T::String, Ok(s("&HFFFF"))),
        ("&HFFFF", T::Variant, Ok(s("&HFFFF"))),
        (wide, T::Double, Ok(V::Double(-1.0))),
        (wide, T::Currency, Err(E::Overflow)),
        (wide, T::Long, Err(E::TypeMismatch)),
        (wide, T::Integer, Err(E::TypeMismatch)),
        (wide, T::Single, Err(E::TypeMismatch)),
        ("2.50000000000000000001", T::Long, Ok(V::Long(3))),
        ("16777217.0000001", T::Single, Ok(V::Single(16_777_216.0))),
        ("922337203685477.5807", T::Currency, Ok(V::Currency(i64::MAX))),
        ("0E10", T::Long, Err(E::Overflow)),
        ("0E10", T::Integer, Ok(V::Integer(0))),
        ("1E400", T::Boolean, Err(E::Overflow)),
        ("1E9999999999", T::Double, Err(E::TypeMismatch)),
        ("$5", T::Integer, Ok(V::Integer(5))),
    ] {
        assert_eq!(s(text).convert(target), want, "{text} {target:?}");
    }
}

#[test]
fn the_words_true_and_false_as_a_boolean() {
    let boolean = |text: &str| s(text).convert(T::Boolean);
    for (text, want) in [
        ("TRUE", true),
        ("false", false),
        ("#TRUE#", true),
        ("#FALSE#", false),
        ("\u{ff34}\u{ff32}\u{ff35}\u{ff25}", true),
        ("\u{ff46}alse", false),
        ("Tr\u{ad}ue", true),
        ("Fal\u{200c}\u{640}se\0", false),
    ] {
        assert_eq!(boolean(text), Ok(V::Boolean(want)), "{text:?}");
    }
    for text in [" True", "False ", "#true#", "Tru", "Tr\u{fc}e", "\u{ff11}"] {
        assert_eq!(boolean(text), Err(E::TypeMismatch), "{text:?}");
    }
}

#[test]
fn text_with_a_currency_is_a_currency_in_a_sum_and_a_double_in_a_product() {
    let cy = V::Currency;
    for apply in [typed, held] {
        assert_eq!(apply(Add, cy(10_000), s("0.25")), Ok(cy(12_500)));
        assert_eq!(apply(Add, s("0.25"), cy(10_000)), Ok(cy(12_500)));
        assert_eq!(apply(Sub, s("5"), cy(10_000)), Ok(cy(40_000)));
        assert_eq!(apply(Add, cy(1), s("922337203685477.5806")), Ok(cy(i64::MAX)));
        assert_eq!(apply(Add, cy(0), s("0E15")), Err(E::Overflow));
        assert_eq!(apply(Add, cy(0), s("x")), Err(E::TypeMismatch));
        assert_eq!(apply(Mul, cy(20_000), s("1.5")), Ok(V::Double(3.0)));
        assert_eq!(apply(Div, s("3"), cy(20_000)), Ok(V::Double(1.5)));
    }
}

#[test]
fn text_is_a_double_in_other_arithmetic() {
    for apply in [typed, held] {
        assert_eq!(apply(Add, s("&HFFFF"), V::Integer(1)), Ok(V::Double(65_536.0)));
        assert_eq!(apply(Sub, s("3"), s("1")), Ok(V::Double(2.0)));
        assert_eq!(apply(Mul, s("(2)"), V::Byte(3)), Ok(V::Double(-6.0)));
        assert_eq!(apply(Pow, s("2"), s("3")), Ok(V::Double(8.0)));
        assert_eq!(apply(Mul, s("1E400"), V::Integer(0)), Err(E::Overflow));
        assert_eq!(apply(Div, V::Integer(1), s("1E400")), Err(E::Overflow));
    }
}

#[test]
fn text_is_a_long_in_bitwise_operators_and_whole_number_division() {
    for apply in [typed, held] {
        assert_eq!(apply(And, s("&HFFFFFFFF"), V::Integer(255)), Ok(V::Long(255)));
        assert_eq!(apply(Or, s("2.50000000000000000001"), V::Integer(0)), Ok(V::Long(3)));
        assert_eq!(apply(Xor, V::Integer(1), s("3")), Ok(V::Long(2)));
        assert_eq!(apply(Or, s("0E10"), V::Integer(0)), Err(E::Overflow));
        assert_eq!(apply(IDiv, s("7"), V::Integer(2)), Ok(V::Long(3)));
        assert_eq!(apply(Mod, V::Integer(7), s("3")), Ok(V::Long(1)));
        assert_eq!(apply(IDiv, s("3000000000"), V::Integer(1)), Err(E::Overflow));
        assert_eq!(apply(IDiv, V::Integer(1), s("0.5")), Err(E::DivisionByZero));
    }
    // Too many digits for a Long.
    assert_eq!(typed(And, s("&HFFFFFFFFFFFFFFFF"), V::Integer(1)), Err(E::TypeMismatch));
    let not = |text: &str, variant| operand(s(text), variant).not().map(|o| o.value);
    assert_eq!(not("0", false), Ok(V::Long(-1)));
    assert_eq!(not("&HFFFF", false), Ok(V::Long(-65_536)));
    assert_eq!(not("0E10", false), Err(E::Overflow));
}

#[test]
fn text_that_is_no_long_may_be_a_boolean_in_an_operation_of_variants() {
    assert_eq!(typed(And, s("True"), V::Integer(5)), Err(E::TypeMismatch));
    assert_eq!(held(And, s("True"), V::Integer(5)), Ok(V::Integer(5)));
    assert_eq!(held(And, s("True"), s("False")), Ok(V::Boolean(false)));
    // Sixteen digits are too many for a Long, but not for a Boolean.
    assert_eq!(held(And, s("&HFFFFFFFFFFFFFFFF"), V::Integer(5)), Ok(V::Integer(5)));
    assert_eq!(held(IDiv, V::Integer(6), s("True")), Ok(V::Integer(-6)));
    assert_eq!(held(And, s("yes"), V::Integer(5)), Err(E::TypeMismatch));
    assert_eq!(operand(s("True"), false).not(), Err(E::TypeMismatch));
    assert_eq!(operand(s("True"), true).not(), Ok(operand(V::Boolean(false), true)));
}

#[test]
fn text_is_converted_before_a_null_is_seen() {
    assert_eq!(typed(And, V::Null, s("0")), Ok(V::Long(0)));
    assert_eq!(typed(Or, V::Null, s("True")), Ok(V::Boolean(true)));
    assert_eq!(typed(Or, s("0E10"), V::Null), Err(E::Overflow));
    assert_eq!(typed(Xor, V::Null, s("True")), Ok(V::Null));
    assert_eq!(typed(Xor, V::Null, s("1E10")), Err(E::Overflow));
    assert_eq!(typed(IDiv, s("True"), V::Null), Ok(V::Null));
    assert_eq!(typed(IDiv, s("yes"), V::Null), Err(E::TypeMismatch));
}

#[test]
fn text_that_divides_a_boolean_is_a_boolean() {
    let t = V::Boolean(true);
    assert_eq!(typed(IDiv, t.clone(), s("5")), Ok(V::Boolean(true)));
    assert_eq!(typed(IDiv, t.clone(), s("True")), Ok(V::Boolean(true)));
    assert_eq!(typed(Mod, t.clone(), s("5")), Ok(V::Boolean(false)));
    assert_eq!(typed(IDiv, t.clone(), s("0")), Err(E::DivisionByZero));
    assert_eq!(typed(IDiv, s("5"), t.clone()), Ok(V::Long(-5)));
    assert_eq!(held(IDiv, t, s("1")), Ok(V::Long(-1)));
}

#[test]
fn a_comparison_reads_text_as_the_type_of_the_other_side() {
    let yes = Ok(V::Boolean(true));
    let no = Ok(V::Boolean(false));
    assert_eq!(typed(Eq, s("0.1"), V::Single(0.1)), yes);
    assert_eq!(typed(Eq, V::Single(0.1), s("0.1")), yes);
    assert_eq!(held(Eq, s("0.1"), V::Single(0.1)), no);
    assert_eq!(typed(Eq, s("0.1"), V::Double(0.1)), yes);
    assert_eq!(typed(Eq, s("&HFFFF"), V::Integer(-1)), no);
    assert_eq!(typed(Eq, V::Long(65_535), s("&HFFFF")), yes);
    assert_eq!(typed(Eq, s("1.50004"), V::Currency(15_000)), yes);
    assert_eq!(typed(Lt, V::Currency(15_000), s("1E15")), Err(E::Overflow));
    assert_eq!(typed(Eq, s("5"), V::Boolean(true)), yes);
    assert_eq!(typed(Eq, V::Boolean(false), s("False")), yes);
    assert_eq!(typed(Eq, V::Boolean(false), s("yes")), Err(E::TypeMismatch));
    assert_eq!(typed(Eq, s("1/1/2000"), V::Date(36_526.0)), yes);
    assert_eq!(typed(Eq, s("1E400"), V::Integer(1)), Err(E::Overflow));
}

#[test]
fn text_is_read_as_a_date_before_it_is_read_as_a_number() {
    let date = |text: &str| s(text).convert(T::Date);
    for (text, want) in [
        ("15/3/20", 42_083.0),
        ("1/1/30", 47_484.0),
        ("1/1/50", 18_264.0),
        // An hour and minutes, not one and a half days.
        ("1.5", 65.0 / 1_440.0),
        ("5", 5.0),
        (" $5- ", -5.0),
        ("1E-400", 0.0),
        ("&H10", 16.0),
        ("2958465.75", 2_958_465.75),
        ("-657434.75", -657_434.75),
    ] {
        assert_eq!(date(text), Ok(V::Date(want)), "{text}");
    }
    for text in ["2958466", "-657435", "1E300", "1E400", "1E9999999999", "", "x", "True"] {
        assert_eq!(date(text), Err(E::TypeMismatch), "{text}");
    }
}

/// `(code, offset, length)` of every report of `src`.
fn found(src: &str) -> Vec<(u32, u32, u32)> {
    parse(src).found
}

#[test]
fn a_constant_of_a_declared_type_takes_its_value_from_text() {
    // The division fails unless the comparison holds.
    for (declared, text, value) in [
        ("Integer", "&HFFFF", "-1"),
        ("Long", "&HFFFF", "65535"),
        ("Double", "&HFFFF", "65535"),
        ("Byte", "&H100000005", "5"),
        ("Currency", "0.00015", "0.0002@"),
        ("Single", "$16,777,217", "16777216"),
        ("Boolean", "#TRUE#", "True"),
        ("Date", "15/3/20", "#3/20/2015#"),
    ] {
        let first = format!("Const c As {declared} = \"{text}\"\n");
        assert_eq!(found(&format!("{first}Const d = 1 / (c = {value})\n")), vec![], "{declared} {text}");
        let at = first.len() as u32 + 6;
        assert_eq!(found(&format!("{first}Const d = 1 / (c <> {value})\n")), vec![(11, at, 1)], "{declared} {text}");
    }
}

#[test]
fn a_constant_whose_text_has_no_value_is_reported_at_its_name() {
    for (declared, text, code) in [
        ("Byte", "&HFFFF", 6),
        ("Long", "0E10", 6),
        ("Long", "&H100000000000", 13),
        ("Integer", "", 13),
        ("Double", "1E400", 6),
        ("Double", "1E9999999999", 13),
        ("Boolean", " True", 13),
        ("Date", "2958466", 13),
        ("Date", "1E400", 13),
    ] {
        assert_eq!(found(&format!("Const c As {declared} = \"{text}\"\n")), vec![(code, 6, 1)], "{declared} {text}");
    }
}
