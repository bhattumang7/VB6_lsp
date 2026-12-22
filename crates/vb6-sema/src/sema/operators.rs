//! The types a binary operator computes in.
//!
//! Each operand is converted to a type chosen by the operator and the pair of
//! operand types, and the operator then produces its result from those.

use super::types::VbaType;
use crate::frontend::ast::{BinOpKind, UnOpKind};

/// How a binary operator treats one pair of operand types.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct OperatorTypes {
    /// What the left operand is converted to.
    pub left: VbaType,
    /// What the right operand is converted to.
    pub right: VbaType,
    pub result: VbaType,
    /// The right operand is evaluated first. A comparison is then mirrored.
    pub swapped: bool,
    /// Two strings added are concatenated.
    pub concatenates: bool,
    /// A date result is computed as a `Double` and converted afterwards.
    pub date_from_double: bool,
}

/// The type `-` or `Not` computes in for an operand of this type, which is
/// also the type of its result.
pub fn unary_type(op: UnOpKind, operand: &VbaType) -> VbaType {
    use VbaType as T;
    match (op, operand) {
        (UnOpKind::Neg, T::Byte | T::Boolean) => T::Integer,
        (UnOpKind::Neg, T::String) => T::Double,
        (UnOpKind::Not, T::Single | T::Double | T::Currency | T::String | T::Date) => T::Long,
        _ => operand.clone(),
    }
}

const BY: u8 = 0;
const IN: u8 = 1;
const LO: u8 = 2;
const SI: u8 = 3;
const DB: u8 = 4;
const CU: u8 = 5;
const VA: u8 = 6;
const ST: u8 = 7;
const BO: u8 = 8;
const DT: u8 = 9;
/// No common type.
const NO: u8 = 10;

/// The type a pair is computed in, by the left then the right operand's type, in
/// the order of the constants above.
type Table = [[u8; 10]; 10];

#[rustfmt::skip]
const ADDITIVE: Table = [
    [BY, IN, LO, SI, DB, CU, VA, DB, IN, DT],
    [IN, IN, LO, SI, DB, CU, VA, DB, IN, DT],
    [LO, LO, LO, DB, DB, CU, VA, DB, LO, DT],
    [SI, SI, DB, SI, DB, CU, VA, DB, SI, DT],
    [DB, DB, DB, DB, DB, CU, VA, DB, DB, DT],
    [CU, CU, CU, CU, CU, CU, VA, CU, CU, DT],
    [VA, VA, VA, VA, VA, VA, VA, VA, VA, VA],
    [DB, DB, DB, DB, DB, CU, VA, DB, DB, DT],
    [IN, IN, LO, SI, DB, CU, VA, DB, IN, DT],
    [DT, DT, DT, DT, DT, DT, VA, DT, DT, DT],
];

#[rustfmt::skip]
const PRODUCT: Table = [
    [BY, IN, LO, SI, DB, NO, VA, DB, IN, DB],
    [IN, IN, LO, SI, DB, NO, VA, DB, IN, DB],
    [LO, LO, LO, DB, DB, CU, VA, DB, LO, DB],
    [SI, SI, DB, SI, DB, DB, VA, DB, SI, DB],
    [DB, DB, DB, DB, DB, DB, VA, DB, DB, DB],
    [NO, NO, CU, DB, DB, CU, VA, DB, CU, DB],
    [VA, VA, VA, VA, VA, VA, VA, VA, VA, VA],
    [DB, DB, DB, DB, DB, DB, VA, DB, DB, DB],
    [IN, IN, LO, SI, DB, CU, VA, DB, IN, DB],
    [DB, DB, DB, DB, DB, DB, VA, DB, DB, DB],
];

#[rustfmt::skip]
const QUOTIENT: Table = [
    [DB, DB, DB, SI, DB, DB, VA, DB, DB, DB],
    [DB, DB, DB, SI, DB, DB, VA, DB, DB, DB],
    [DB, DB, DB, DB, DB, DB, VA, DB, DB, DB],
    [SI, SI, DB, SI, DB, DB, VA, DB, SI, DB],
    [DB, DB, DB, DB, DB, DB, VA, DB, DB, DB],
    [DB, DB, DB, DB, DB, DB, VA, DB, DB, DB],
    [VA, VA, VA, VA, VA, VA, VA, VA, VA, VA],
    [DB, DB, DB, DB, DB, DB, VA, DB, DB, DB],
    [DB, DB, DB, SI, DB, DB, VA, DB, DB, DB],
    [DB, DB, DB, DB, DB, DB, VA, DB, DB, DB],
];

#[rustfmt::skip]
const INTEGRAL: Table = [
    [BY, IN, LO, LO, LO, LO, VA, LO, IN, LO],
    [IN, IN, LO, LO, LO, LO, VA, LO, IN, LO],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
    [VA, VA, VA, VA, VA, VA, VA, VA, VA, VA],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
    [IN, IN, LO, LO, LO, LO, VA, BO, IN, LO],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
];

#[rustfmt::skip]
const LOGICAL: Table = [
    [BY, IN, LO, LO, LO, LO, VA, LO, IN, LO],
    [IN, IN, LO, LO, LO, LO, VA, LO, IN, LO],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
    [VA, VA, VA, VA, VA, VA, VA, VA, VA, VA],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
    [IN, IN, LO, LO, LO, LO, VA, LO, BO, LO],
    [LO, LO, LO, LO, LO, LO, VA, LO, LO, LO],
];

#[rustfmt::skip]
const COMPARISON: Table = [
    [BY, IN, LO, SI, DB, CU, VA, DB, BY, DT],
    [IN, IN, LO, SI, DB, CU, VA, DB, IN, DT],
    [LO, LO, LO, DB, DB, CU, VA, DB, LO, DT],
    [SI, SI, DB, SI, SI, CU, VA, SI, SI, DT],
    [DB, DB, DB, SI, DB, CU, VA, DB, DB, DT],
    [CU, CU, CU, CU, CU, CU, VA, CU, CU, DT],
    [VA, VA, VA, VA, VA, VA, VA, VA, VA, VA],
    [DB, DB, DB, SI, DB, CU, VA, ST, BO, DT],
    [BY, IN, LO, SI, DB, CU, VA, BO, BO, DT],
    [DT, DT, DT, DT, DT, DT, VA, DT, DT, DT],
];

#[rustfmt::skip]
const CONCATENATION: Table = [
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [VA, VA, VA, VA, VA, VA, VA, VA, VA, VA],
    [ST, ST, ST, ST, ST, ST, VA, ST, VA, VA],
    [ST, ST, ST, ST, ST, ST, VA, VA, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, VA, ST, ST],
];

#[rustfmt::skip]
const PATTERN: Table = [
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [VA, VA, VA, VA, VA, VA, VA, VA, ST, VA],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
    [ST, ST, ST, ST, ST, ST, VA, ST, ST, ST],
];

fn class(ty: &VbaType) -> Option<u8> {
    Some(match ty {
        VbaType::Byte => BY,
        VbaType::Integer => IN,
        VbaType::Long => LO,
        VbaType::Single => SI,
        VbaType::Double => DB,
        VbaType::Currency => CU,
        VbaType::Variant => VA,
        VbaType::String => ST,
        VbaType::Boolean => BO,
        VbaType::Date => DT,
        _ => return None,
    })
}

fn of_class(class: u8) -> VbaType {
    match class {
        BY => VbaType::Byte,
        IN => VbaType::Integer,
        LO => VbaType::Long,
        SI => VbaType::Single,
        DB => VbaType::Double,
        CU => VbaType::Currency,
        VA => VbaType::Variant,
        ST => VbaType::String,
        BO => VbaType::Boolean,
        _ => VbaType::Date,
    }
}

/// The type an operand of class `from` has once converted for the class `to`.
/// Only a string or a `Variant` is made into a date; a number that meets a date
/// is made into a `Double`.
fn operand(from: u8, to: u8) -> u8 {
    if to == DT && !matches!(from, DT | ST | VA) {
        DB
    } else {
        to
    }
}

fn types(left: u8, right: u8, result: u8) -> OperatorTypes {
    OperatorTypes {
        left: of_class(left),
        right: of_class(right),
        result: of_class(result),
        swapped: false,
        concatenates: false,
        date_from_double: result == DT && left == DT,
    }
}

/// The types `op` computes in for operands of these types. `None` if the types
/// do not go together, or one is an object, record or array.
pub fn operator_types(op: BinOpKind, lhs: &VbaType, rhs: &VbaType) -> Option<OperatorTypes> {
    use BinOpKind as B;
    let (l, r) = (class(lhs)?, class(rhs)?);
    let comparison = matches!(op, B::Eq | B::Ne | B::Lt | B::Gt | B::Le | B::Ge);
    let below_currency = |c: u8| matches!(c, BY | IN | LO | SI | DB);
    let table = match op {
        B::Eq | B::Ne | B::Lt | B::Gt | B::Le | B::Ge => {
            // Currency against a number: the Currency operand is first and the
            // other becomes a `Double`.
            if l == CU && below_currency(r) {
                return Some(types(CU, DB, BO));
            }
            if r == CU && below_currency(l) {
                return Some(OperatorTypes { swapped: true, ..types(DB, CU, BO) });
            }
            &COMPARISON
        }
        B::Add => {
            if l == ST && r == ST {
                return Some(OperatorTypes { concatenates: true, ..types(ST, ST, ST) });
            }
            &ADDITIVE
        }
        B::Sub => {
            // Two dates differ by a number of days; a date less or plus a number
            // is a date.
            if l == DT && r == DT {
                return Some(types(DT, DT, DB));
            }
            if l == DT && r != VA {
                return Some(types(DT, DB, DT));
            }
            if r == DT && l != VA {
                return Some(types(DB, DT, DT));
            }
            &ADDITIVE
        }
        B::Mul => {
            // Currency times a whole number stays exact.
            let whole = |c: u8| matches!(c, BY | IN);
            let widened = |c: u8| if c == BY { IN } else { c };
            if l == CU && whole(r) {
                return Some(types(CU, widened(r), CU));
            }
            if r == CU && whole(l) {
                return Some(OperatorTypes { swapped: true, ..types(widened(l), CU, CU) });
            }
            &PRODUCT
        }
        B::Pow => {
            let to = if l == VA || r == VA { VA } else { DB };
            return Some(types(to, to, to));
        }
        B::Div => &QUOTIENT,
        B::IDiv | B::Mod => &INTEGRAL,
        B::And | B::Or | B::Xor | B::Eqv | B::Imp => &LOGICAL,
        B::Cat => &CONCATENATION,
        B::Like => &PATTERN,
        _ => return None,
    };
    let common = table[usize::from(l)][usize::from(r)];
    if common == NO {
        return None;
    }
    let result = if comparison || op == B::Like {
        if common == VA { VA } else { BO }
    } else {
        common
    };
    Some(types(operand(l, common), operand(r, common), result))
}
