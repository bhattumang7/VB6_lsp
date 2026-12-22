//! What each binary operator converts its operands to, for pairs of types.

use vb6_sema::sema::{operator_types, OperatorTypes, VbaType as T};
use vb6_syntax::frontend::ast::BinOpKind as B;

fn plain(left: T, right: T, result: T) -> OperatorTypes {
    OperatorTypes {
        left,
        right,
        result,
        swapped: false,
        concatenates: false,
        date_from_double: false,
    }
}

#[track_caller]
fn check(op: B, lhs: T, rhs: T, expected: OperatorTypes) {
    assert_eq!(operator_types(op, &lhs, &rhs), Some(expected), "{op:?} {lhs:?} {rhs:?}");
}

#[test]
fn addition_takes_a_common_type() {
    for (lhs, rhs, common) in [
        (T::Byte, T::Byte, T::Byte),
        (T::Boolean, T::Boolean, T::Integer),
        (T::Boolean, T::Byte, T::Integer),
        (T::Long, T::Single, T::Double),
        (T::Integer, T::Single, T::Single),
        (T::Currency, T::Double, T::Currency),
        (T::String, T::Boolean, T::Double),
        (T::String, T::Currency, T::Currency),
        (T::Variant, T::String, T::Variant),
    ] {
        check(B::Add, lhs, rhs, plain(common.clone(), common.clone(), common));
    }
    check(
        B::Add,
        T::String,
        T::String,
        OperatorTypes { concatenates: true, ..plain(T::String, T::String, T::String) },
    );
}

#[test]
fn only_text_and_variants_are_converted_to_dates() {
    check(
        B::Add,
        T::Date,
        T::Integer,
        OperatorTypes { date_from_double: true, ..plain(T::Date, T::Double, T::Date) },
    );
    check(B::Add, T::Integer, T::Date, plain(T::Double, T::Date, T::Date));
    check(
        B::Add,
        T::Date,
        T::String,
        OperatorTypes { date_from_double: true, ..plain(T::Date, T::Date, T::Date) },
    );
    check(B::Eq, T::Date, T::Long, plain(T::Date, T::Double, T::Boolean));
}

#[test]
fn subtraction_of_dates() {
    check(B::Sub, T::Date, T::Date, plain(T::Date, T::Date, T::Double));
    check(
        B::Sub,
        T::Date,
        T::String,
        OperatorTypes { date_from_double: true, ..plain(T::Date, T::Double, T::Date) },
    );
    check(B::Sub, T::String, T::Date, plain(T::Double, T::Date, T::Date));
    check(B::Sub, T::Date, T::Variant, plain(T::Variant, T::Variant, T::Variant));
    check(B::Sub, T::String, T::String, plain(T::Double, T::Double, T::Double));
}

#[test]
fn multiplication_and_division() {
    check(B::Mul, T::Currency, T::Byte, plain(T::Currency, T::Integer, T::Currency));
    check(
        B::Mul,
        T::Byte,
        T::Currency,
        OperatorTypes { swapped: true, ..plain(T::Integer, T::Currency, T::Currency) },
    );
    check(B::Mul, T::Long, T::Currency, plain(T::Currency, T::Currency, T::Currency));
    check(B::Mul, T::Single, T::Currency, plain(T::Double, T::Double, T::Double));
    check(B::Mul, T::Date, T::Date, plain(T::Double, T::Double, T::Double));
    check(B::Div, T::Integer, T::Single, plain(T::Single, T::Single, T::Single));
    check(B::Div, T::Long, T::Single, plain(T::Double, T::Double, T::Double));
    check(B::Pow, T::Integer, T::Currency, plain(T::Double, T::Double, T::Double));
    check(B::Pow, T::Integer, T::Variant, plain(T::Variant, T::Variant, T::Variant));
}

#[test]
fn whole_and_logical_operators() {
    for op in [B::IDiv, B::Mod, B::And, B::Or, B::Xor, B::Eqv, B::Imp] {
        check(op, T::Single, T::Integer, plain(T::Long, T::Long, T::Long));
        check(op, T::Byte, T::Boolean, plain(T::Integer, T::Integer, T::Integer));
    }
    check(B::IDiv, T::Boolean, T::String, plain(T::Boolean, T::Boolean, T::Boolean));
    check(B::IDiv, T::String, T::Boolean, plain(T::Long, T::Long, T::Long));
    check(B::And, T::Boolean, T::Boolean, plain(T::Boolean, T::Boolean, T::Boolean));
    check(B::And, T::Boolean, T::String, plain(T::Long, T::Long, T::Long));
}

#[test]
fn comparisons() {
    for op in [B::Eq, B::Ne, B::Lt, B::Gt, B::Le, B::Ge] {
        check(op, T::Currency, T::Long, plain(T::Currency, T::Double, T::Boolean));
        check(
            op,
            T::Long,
            T::Currency,
            OperatorTypes { swapped: true, ..plain(T::Double, T::Currency, T::Boolean) },
        );
        check(op, T::Currency, T::Boolean, plain(T::Currency, T::Currency, T::Boolean));
        check(op, T::Variant, T::Long, plain(T::Variant, T::Variant, T::Variant));
    }
    check(B::Eq, T::Long, T::Single, plain(T::Double, T::Double, T::Boolean));
    check(B::Eq, T::String, T::String, plain(T::String, T::String, T::Boolean));
    check(B::Eq, T::String, T::Date, plain(T::Date, T::Date, T::Boolean));
}

#[test]
fn concatenation_and_like() {
    check(B::Cat, T::Integer, T::Long, plain(T::String, T::String, T::String));
    check(B::Cat, T::Variant, T::String, plain(T::Variant, T::Variant, T::Variant));
    check(B::Cat, T::String, T::Boolean, plain(T::Variant, T::Variant, T::Variant));
    check(B::Cat, T::Boolean, T::Boolean, plain(T::String, T::String, T::String));
    check(B::Like, T::String, T::Integer, plain(T::String, T::String, T::Boolean));
    check(B::Like, T::String, T::Variant, plain(T::Variant, T::Variant, T::Variant));
}

#[test]
fn objects_and_records_have_no_common_type() {
    for ty in [T::Object, T::Decimal, T::UserDefined(1), T::Array(Box::new(T::Long))] {
        assert_eq!(operator_types(B::Add, &ty, &T::Long), None, "{ty:?}");
        assert_eq!(operator_types(B::Add, &T::Long, &ty), None, "{ty:?}");
    }
}
