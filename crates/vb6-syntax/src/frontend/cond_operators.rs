//! The types an operator of a directive computes in.
//!
//! A value written in a directive has a type of its own, and what an operator makes of two
//! types is known before anything is computed. A constant reached by name, `Empty`, `Null` and
//! what `CVar` gives are Variants, whose type is known only once there is a value.

/// The type of an operand or a result.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ValueType {
    Byte,
    Integer,
    Long,
    Single,
    Double,
    Currency,
    Variant,
    Text,
    Boolean,
    Date,
}

/// An operator between two operands.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum BinaryOp {
    Mul,
    Div,
    IDiv,
    Mod,
    Add,
    Sub,
    Pow,
    Cat,
    Eq,
    Ne,
    Lt,
    Gt,
    Le,
    Ge,
    Like,
    Is,
    And,
    Or,
    Xor,
    Eqv,
    Imp,
}

impl BinaryOp {
    /// Whether the operator orders its operands.
    pub fn is_comparison(self) -> bool {
        matches!(self, BinaryOp::Eq | BinaryOp::Ne | BinaryOp::Lt | BinaryOp::Gt | BinaryOp::Le | BinaryOp::Ge)
    }

    /// The comparison that gives the same with its operands exchanged.
    fn mirrored(self) -> BinaryOp {
        match self {
            BinaryOp::Lt => BinaryOp::Gt,
            BinaryOp::Gt => BinaryOp::Lt,
            BinaryOp::Le => BinaryOp::Ge,
            BinaryOp::Ge => BinaryOp::Le,
            other => other,
        }
    }
}

/// An operator, or a built-in function, of one operand.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum UnaryOp {
    Not,
    Negate,
    Abs,
    Int,
    Fix,
    Sgn,
    Len,
    LenB,
}

/// How an operator treats a pair of operand types.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct BinaryTypes {
    /// The operator to apply: the mirrored comparison when the operands are exchanged.
    pub op: BinaryOp,
    /// What the operand written first and the one written second are converted to.
    pub left: ValueType,
    pub right: ValueType,
    pub result: ValueType,
    /// The operand written second is worked out first and stands on the left.
    pub exchanged: bool,
    /// The result is a Date, and must be one that has a date.
    pub checks_date: bool,
}

use ValueType::{
    Boolean as BO, Byte as BY, Currency as CU, Date as DT, Double as DB, Integer as IN, Long as LO, Single as SI, Text as ST,
    Variant as VA,
};

/// The type a pair is computed in, by the type of the left operand and then of the right one,
/// both in the order of [`ValueType`].
type Table = [[ValueType; 10]; 10];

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

/// Currency with a Byte or an Integer has a rule of its own.
#[rustfmt::skip]
const PRODUCT: Table = [
    [BY, IN, LO, SI, DB, CU, VA, DB, IN, DB],
    [IN, IN, LO, SI, DB, CU, VA, DB, IN, DB],
    [LO, LO, LO, DB, DB, CU, VA, DB, LO, DB],
    [SI, SI, DB, SI, DB, DB, VA, DB, SI, DB],
    [DB, DB, DB, DB, DB, DB, VA, DB, DB, DB],
    [CU, CU, CU, DB, DB, CU, VA, DB, CU, DB],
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

/// Currency with a number of a lower type has a rule of its own.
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

/// Everything is matched as text, except that a Variant stays one, but not on the left of a
/// Boolean.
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

impl BinaryTypes {
    fn new(op: BinaryOp, left: ValueType, right: ValueType, result: ValueType) -> BinaryTypes {
        BinaryTypes { op, left, right, result, exchanged: false, checks_date: result == DT && left == DT }
    }

    /// The operands exchanged: `right` is the type of the one written second.
    fn exchanged(op: BinaryOp, left: ValueType, right: ValueType, result: ValueType) -> BinaryTypes {
        BinaryTypes { exchanged: true, ..BinaryTypes::new(op.mirrored(), left, right, result) }
    }
}

/// The type an operand of type `from` has once it is converted for a pair computed in `to`: only
/// text and Variants are made into Dates, a number that meets a Date is made into a Double.
fn operand(from: ValueType, to: ValueType) -> ValueType {
    if to == DT && !matches!(from, DT | ST | VA) { DB } else { to }
}

/// The types `op` computes in for operands of the types `left` and `right`. `Is` takes objects
/// and Variants as they are, and is not covered.
pub fn binary_types(op: BinaryOp, left: ValueType, right: ValueType) -> BinaryTypes {
    let either_is_variant = left == VA || right == VA;
    let table = match op {
        BinaryOp::Eq | BinaryOp::Ne | BinaryOp::Lt | BinaryOp::Gt | BinaryOp::Le | BinaryOp::Ge => {
            // Against a number of a lower type the Currency stands first, and the number
            // becomes a Double.
            let lower = |ty: ValueType| matches!(ty, BY | IN | LO | SI | DB);
            if left == CU && lower(right) {
                return BinaryTypes::new(op, CU, DB, BO);
            }
            if right == CU && lower(left) {
                return BinaryTypes::exchanged(op, DB, CU, BO);
            }
            &COMPARISON
        }
        BinaryOp::Add if left == ST && right == ST => return BinaryTypes::new(op, ST, ST, ST),
        BinaryOp::Add => &ADDITIVE,
        BinaryOp::Sub => {
            // Two Dates are a number of days apart; a Date and a number make a Date.
            if left == DT && right == DT {
                return BinaryTypes { checks_date: false, ..BinaryTypes::new(op, DT, DT, DB) };
            }
            if left == DT && right != VA {
                return BinaryTypes::new(op, DT, DB, DT);
            }
            if right == DT && left != VA {
                return BinaryTypes::new(op, DB, DT, DT);
            }
            &ADDITIVE
        }
        BinaryOp::Mul => {
            // Currency times a small whole number: the Currency stands first.
            if left == CU && matches!(right, BY | IN) {
                return BinaryTypes::new(op, CU, IN, CU);
            }
            if right == CU && matches!(left, BY | IN) {
                return BinaryTypes::exchanged(op, IN, CU, CU);
            }
            &PRODUCT
        }
        BinaryOp::Pow => {
            let ty = if either_is_variant { VA } else { DB };
            return BinaryTypes::new(op, ty, ty, ty);
        }
        BinaryOp::Div => &QUOTIENT,
        BinaryOp::IDiv | BinaryOp::Mod => &INTEGRAL,
        BinaryOp::And | BinaryOp::Or | BinaryOp::Xor | BinaryOp::Eqv | BinaryOp::Imp => &LOGICAL,
        BinaryOp::Cat => &CONCATENATION,
        BinaryOp::Like => &PATTERN,
        BinaryOp::Is => return BinaryTypes::new(op, left, right, BO),
    };
    let common = table[left as usize][right as usize];
    let result = match (op.is_comparison() || op == BinaryOp::Like, common) {
        (true, VA) => VA,
        (true, _) => BO,
        (false, _) => common,
    };
    BinaryTypes::new(op, operand(left, common), operand(right, common), result)
}

/// The type an operand of type `ty` is converted to for `op`, and the type of the result.
/// `None` for the length of something that is not text.
pub fn unary_types(op: UnaryOp, ty: ValueType) -> Option<(ValueType, ValueType)> {
    let same = |ty| Some((ty, ty));
    match (op, ty) {
        (UnaryOp::Not, BY | IN | LO | BO | VA) => same(ty),
        (UnaryOp::Not, _) => same(LO),
        (UnaryOp::Negate, BY) => same(IN),
        (UnaryOp::Sgn, BY | BO) => Some((IN, IN)),
        (UnaryOp::Sgn, VA | ST | DT) => Some((DB, IN)),
        (UnaryOp::Sgn, _) => Some((ty, IN)),
        (UnaryOp::Len | UnaryOp::LenB, ST) => Some((ST, LO)),
        (UnaryOp::Len | UnaryOp::LenB, VA) => same(VA),
        (UnaryOp::Len | UnaryOp::LenB, _) => None,
        (_, ST) => same(DB),
        (_, BO) => same(IN),
        (_, _) => same(ty),
    }
}
