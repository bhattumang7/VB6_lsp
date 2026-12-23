//! The expression of an `#If`, `#ElseIf` or `#Const` directive: compiled first, then run.
//!
//! The parser gives the expression as a list of items, each operator after its operands. All of
//! it is compiled before any of it is run, so an operand that can never be right is reported
//! rather than a division by zero before it. Compiling finds the type of every operand that has
//! one, and with it the conversions and the operations; running works on a stack of values.

use std::cmp::Ordering;

use super::cond_compile::{
    CcValue, ERR_DIVISION_BY_ZERO, ERR_INVALID_PROCEDURE_CALL, ERR_OVERFLOW, ERR_TYPE_MISMATCH, ERR_VARIABLE_NOT_DEFINED,
};
use super::cond_conversions::{check, check_date, stored_double, Manner, Value};
use super::cond_operators::{binary_types, unary_types, BinaryOp, BinaryTypes, UnaryOp, ValueType};
use super::cond_variant::{self, compare_units, currency_product, matches_pattern, power_of, text_length, Compared};
use super::diagnostics::{ERR_INVALID_USE_OF_OBJECT, ERR_VARIABLE_REQUIRED};
use super::extended::{Extended, FloatStatus, DOUBLE_BITS, SINGLE_BITS};
use super::text_order::compare_ignoring_case;

/// An operand or an operator of an expression, in the order they are computed.
#[derive(Clone, Debug, PartialEq)]
pub enum CcItem {
    /// A value written out: a literal, `True`, `False`, `Empty`, `Null` or `Nothing`.
    Literal(CcValue),
    /// The value of a constant reached by name.
    Name(CcValue),
    /// A name that no constant can have, such as a member of something or a call.
    Undefined,
    Unary(UnaryOp),
    Binary(BinaryOp),
    /// A conversion function.
    Convert(ValueType),
    /// `CVErr`.
    MakeError,
}

/// What a built-in function does with its argument. `None` for any other name.
pub fn function_named(name: &str) -> Option<CcItem> {
    Some(match name.to_ascii_lowercase().as_str() {
        "abs" => CcItem::Unary(UnaryOp::Abs),
        "int" => CcItem::Unary(UnaryOp::Int),
        "fix" => CcItem::Unary(UnaryOp::Fix),
        "sgn" => CcItem::Unary(UnaryOp::Sgn),
        "len" => CcItem::Unary(UnaryOp::Len),
        "lenb" => CcItem::Unary(UnaryOp::LenB),
        "cbool" => CcItem::Convert(ValueType::Boolean),
        "cbyte" => CcItem::Convert(ValueType::Byte),
        "cint" => CcItem::Convert(ValueType::Integer),
        "clng" => CcItem::Convert(ValueType::Long),
        "csng" => CcItem::Convert(ValueType::Single),
        "cdbl" => CcItem::Convert(ValueType::Double),
        "ccur" => CcItem::Convert(ValueType::Currency),
        "cdate" => CcItem::Convert(ValueType::Date),
        "cstr" => CcItem::Convert(ValueType::Text),
        "cvar" => CcItem::Convert(ValueType::Variant),
        "cverr" => CcItem::MakeError,
        _ => return None,
    })
}

/// The value a `#Const` gives its name, or the number of the error the expression raises.
pub fn evaluate(items: &[CcItem]) -> Result<CcValue, u32> {
    match compile_and_run(items, ValueType::Variant)? {
        Value::Variant { value, .. } => Ok(value),
        _ => unreachable!("the expression was converted to a Variant"),
    }
}

/// Whether the condition of an `#If` or `#ElseIf` holds, or the number of the error it raises.
pub fn condition(items: &[CcItem]) -> Result<bool, u32> {
    match compile_and_run(items, ValueType::Boolean)? {
        Value::Boolean(number) => Ok(number != 0),
        _ => unreachable!("the expression was converted to a Boolean"),
    }
}

fn compile_and_run(items: &[CcItem], result: ValueType) -> Result<Value, u32> {
    let mut program = Program::default();
    for item in items {
        program.compile(item)?;
    }
    program.convert(result, Manner::Operand)?;
    program.run()
}

/// One step of a compiled expression.
#[derive(Clone, Debug)]
enum Step {
    Push(Value),
    /// The operand is taken as it is.
    Keep,
    Convert { from: ValueType, to: ValueType, manner: Manner },
    /// The operand has the type `ty`.
    Unary { op: UnaryOp, ty: ValueType },
    /// `folded` when both operands are made of whole literals alone.
    Binary { types: BinaryTypes, folded: bool },
    /// The result must be a number that is a Date.
    CheckDate,
    MakeError,
}

/// An operand that has been compiled. The steps that compute it are those from `start` up to
/// the next operand; the last of them is there for its conversion.
#[derive(Clone, Copy)]
struct Operand {
    /// `None` for the `Nothing` of the language.
    ty: Option<ValueType>,
    start: usize,
    /// Made of whole literals alone.
    constant: bool,
}

#[derive(Default)]
struct Program {
    steps: Vec<Step>,
    operands: Vec<Operand>,
}

/// Whether a type is one of the types of whole numbers, Boolean included.
fn is_whole(ty: ValueType) -> bool {
    matches!(ty, ValueType::Byte | ValueType::Integer | ValueType::Long | ValueType::Boolean)
}

/// Whether a value made of whole literals is still one once it is converted.
fn stays_constant(from: ValueType, to: ValueType) -> bool {
    use ValueType::{Boolean, Byte, Integer, Long};
    from == to || (is_whole(from) && to == Boolean) || matches!((from, to), (Boolean, Byte | Integer) | (Integer, Long))
}

impl Program {
    fn compile(&mut self, item: &CcItem) -> Result<(), u32> {
        match item {
            CcItem::Literal(CcValue::Nothing) => self.push(Value::variant(CcValue::Nothing), None, false),
            CcItem::Literal(value) => match Value::typed(value) {
                Some((value, ty)) => self.push(value, Some(ty), is_whole(ty)),
                None => self.push(Value::variant(value.clone()), Some(ValueType::Variant), false),
            },
            CcItem::Name(value) => self.push(Value::variant(value.clone()), Some(ValueType::Variant), false),
            CcItem::Undefined => return Err(ERR_VARIABLE_NOT_DEFINED),
            CcItem::Unary(op) => self.unary(*op)?,
            CcItem::Binary(BinaryOp::Is) => self.is_operator()?,
            CcItem::Binary(op) => self.binary(*op)?,
            CcItem::Convert(to) => self.convert(*to, Manner::Function)?,
            CcItem::MakeError => {
                self.convert(ValueType::Long, Manner::Operand)?;
                self.finish(Step::MakeError, ValueType::Variant, false, None);
            }
        }
        Ok(())
    }

    fn push(&mut self, value: Value, ty: Option<ValueType>, constant: bool) {
        self.operands.push(Operand { ty, start: self.steps.len(), constant });
        self.steps.push(Step::Push(value));
        self.steps.push(Step::Keep);
    }

    /// The operand compiled last.
    fn last(&mut self) -> &mut Operand {
        self.operands.last_mut().expect("an operator stands after its operands")
    }

    /// Adds the step that makes the last operand's new value, and the place for its conversion.
    fn finish(&mut self, step: Step, ty: ValueType, constant: bool, then: Option<Step>) {
        self.steps.push(step);
        self.steps.extend(then);
        self.steps.push(Step::Keep);
        let operand = self.last();
        operand.ty = Some(ty);
        operand.constant = constant;
    }

    /// Converts the last operand. A second conversion takes a step of its own.
    fn convert(&mut self, to: ValueType, manner: Manner) -> Result<(), u32> {
        let operand = *self.last();
        let Some(from) = operand.ty else {
            if to != ValueType::Variant {
                return Err(ERR_INVALID_USE_OF_OBJECT);
            }
            self.last().ty = Some(to);
            return Ok(());
        };
        let constant = operand.constant && stays_constant(from, to);
        self.finish(Step::Convert { from, to, manner }, to, constant, None);
        Ok(())
    }

    fn unary(&mut self, op: UnaryOp) -> Result<(), u32> {
        let from = self.last().ty.ok_or(ERR_INVALID_USE_OF_OBJECT)?;
        let (ty, result) = unary_types(op, from).ok_or(ERR_VARIABLE_REQUIRED)?;
        if ty != from {
            self.convert(ty, Manner::Operand)?;
        }
        let constant = self.last().constant && is_whole(result);
        let checked = (result == ValueType::Date).then_some(Step::CheckDate);
        self.finish(Step::Unary { op, ty }, result, constant, checked);
        Ok(())
    }

    /// The last two operands, the one written second taken off.
    fn two_operands(&mut self) -> (Operand, Operand) {
        let right = self.operands.pop().expect("an operator stands after its operands");
        (*self.last(), right)
    }

    fn binary(&mut self, op: BinaryOp) -> Result<(), u32> {
        let (left, right) = self.two_operands();
        // The operand written second is looked at first.
        let right_type = right.ty.ok_or(ERR_INVALID_USE_OF_OBJECT)?;
        let left_type = left.ty.ok_or(ERR_INVALID_USE_OF_OBJECT)?;
        let types = binary_types(op, left_type, right_type);
        let manner = if op.is_comparison() { Manner::Compared } else { Manner::Operand };
        // The last step of each operand is the place for its conversion.
        let places = [(right.start - 1, left_type, types.left), (self.steps.len() - 1, right_type, types.right)];
        for (at, from, to) in places {
            if from != to {
                self.steps[at] = Step::Convert { from, to, manner };
            }
        }
        if types.exchanged {
            self.steps[left.start..].rotate_left(right.start - left.start);
        }
        let folded = left.constant
            && right.constant
            && stays_constant(left_type, types.left)
            && stays_constant(right_type, types.right)
            && is_whole(types.result);
        let checked = types.checks_date.then_some(Step::CheckDate);
        self.finish(Step::Binary { types, folded }, types.result, folded, checked);
        Ok(())
    }

    /// `Is` compares objects: `Nothing`, or what a Variant turns out to hold.
    fn is_operator(&mut self) -> Result<(), u32> {
        let (left, right) = self.two_operands();
        if [left.ty, right.ty].iter().any(|ty| !matches!(ty, None | Some(ValueType::Variant))) {
            return Err(ERR_TYPE_MISMATCH);
        }
        let types = binary_types(BinaryOp::Is, ValueType::Variant, ValueType::Variant);
        self.finish(Step::Binary { types, folded: false }, types.result, false, None);
        Ok(())
    }

    fn run(self) -> Result<Value, u32> {
        let mut stack: Vec<Value> = Vec::new();
        let mut status = FloatStatus::default();
        for step in self.steps {
            if let Step::Push(value) = step {
                stack.push(value);
                continue;
            }
            let value = stack.pop().expect("a step has its operand");
            let result = match step {
                Step::Push(_) | Step::Keep => value,
                Step::Convert { from, to, manner } => value.convert(from, to, manner, &mut status)?,
                Step::Unary { op, ty } => unary_value(op, ty, value, &mut status)?,
                Step::Binary { types, folded } => {
                    let left = stack.pop().expect("an operator has two operands");
                    binary_value(&types, folded, left, value, &mut status)?
                }
                Step::CheckDate => match value {
                    Value::Float(number) => {
                        check_date(number)?;
                        Value::Float(number)
                    }
                    other => other,
                },
                Step::MakeError => match value {
                    Value::Long(number @ 0..=0xFFFF) => Value::variant(CcValue::Error(number)),
                    _ => return Err(ERR_INVALID_PROCEDURE_CALL),
                },
            };
            stack.push(result);
        }
        Ok(stack.pop().expect("an expression has a value"))
    }
}

// ── The operators on values that have a type ─────────────────────────────────

fn truth(value: bool) -> Value {
    Value::Boolean(if value { -1 } else { 0 })
}

/// Whether the comparison `op` holds for two values that compare as `order`.
fn holds(op: BinaryOp, order: Ordering) -> bool {
    match op {
        BinaryOp::Eq => order == Ordering::Equal,
        BinaryOp::Ne => order != Ordering::Equal,
        BinaryOp::Lt => order == Ordering::Less,
        BinaryOp::Gt => order == Ordering::Greater,
        BinaryOp::Le => order != Ordering::Greater,
        BinaryOp::Ge => order != Ordering::Less,
        _ => unreachable!("not a comparison"),
    }
}

fn unary_value(op: UnaryOp, ty: ValueType, value: Value, status: &mut FloatStatus) -> Result<Value, u32> {
    let sign = |order: Ordering| Ok(Value::Integer(order as i16));
    match (op, value) {
        (_, Value::Variant { value, .. }) => cond_variant::unary(op, &value).map(Value::variant),
        (UnaryOp::Not, Value::Byte(n)) => Ok(Value::Byte(!n)),
        (UnaryOp::Not, Value::Integer(n)) => Ok(Value::Integer(!n)),
        (UnaryOp::Not, Value::Long(n)) => Ok(Value::Long(!n)),
        (UnaryOp::Not, Value::Boolean(n)) => Ok(Value::Boolean(!n)),
        (UnaryOp::Negate, Value::Integer(n)) => n.checked_neg().map(Value::Integer).ok_or(ERR_OVERFLOW),
        (UnaryOp::Negate, Value::Long(n)) => n.checked_neg().map(Value::Long).ok_or(ERR_OVERFLOW),
        (UnaryOp::Negate, Value::Currency(n)) => n.checked_neg().map(Value::Currency).ok_or(ERR_OVERFLOW),
        (UnaryOp::Negate, Value::Float(n)) => Ok(Value::Float(n.negate())),
        (UnaryOp::Abs, Value::Integer(n)) => n.checked_abs().map(Value::Integer).ok_or(ERR_OVERFLOW),
        (UnaryOp::Abs, Value::Long(n)) => n.checked_abs().map(Value::Long).ok_or(ERR_OVERFLOW),
        (UnaryOp::Abs, Value::Currency(n)) => n.checked_abs().map(Value::Currency).ok_or(ERR_OVERFLOW),
        (UnaryOp::Abs, Value::Float(n)) => Ok(Value::Float(n.abs())),
        (UnaryOp::Int, Value::Float(n)) => Ok(Value::Float(n.floor())),
        (UnaryOp::Fix, Value::Float(n)) => Ok(Value::Float(n.truncate())),
        (UnaryOp::Int, Value::Currency(n)) => {
            n.div_euclid(10_000).checked_mul(10_000).map(Value::Currency).ok_or(ERR_OVERFLOW)
        }
        (UnaryOp::Fix, Value::Currency(n)) => Ok(Value::Currency(n / 10_000 * 10_000)),
        // A whole number is its own whole part, and a Byte its own magnitude.
        (UnaryOp::Abs | UnaryOp::Int | UnaryOp::Fix, whole) => Ok(whole),
        (UnaryOp::Sgn, Value::Integer(n)) => sign(n.cmp(&0)),
        (UnaryOp::Sgn, Value::Long(n)) => sign(n.cmp(&0)),
        (UnaryOp::Sgn, Value::Currency(n)) => sign(n.cmp(&0)),
        (UnaryOp::Sgn, Value::Float(n)) => {
            check(status)?;
            sign(n.compare(Extended::from_i64(0)).unwrap_or(Ordering::Equal))
        }
        (UnaryOp::Len, Value::Text(text)) => Ok(Value::Long(text_length(&text))),
        (UnaryOp::LenB, Value::Text(text)) => Ok(Value::Long(2 * text_length(&text))),
        (op, _) => unreachable!("{op:?} of {ty:?}"),
    }
}

fn binary_value(types: &BinaryTypes, folded: bool, left: Value, right: Value, status: &mut FloatStatus) -> Result<Value, u32> {
    let op = types.op;
    match (left, right) {
        (Value::Variant { value: a, written: a_written }, Value::Variant { value: b, written: b_written }) => {
            if !op.is_comparison() {
                let result = cond_variant::binary(op, &a, &b)?;
                // What `Is` gives is a Boolean, whatever its operands are.
                return Ok(if op == BinaryOp::Is { truth(result == CcValue::TRUE) } else { Value::variant(result) });
            }
            let order = cond_variant::compare(
                Compared { value: &a, written: a_written },
                Compared { value: &b, written: b_written },
            )?;
            Ok(Value::variant(order.map_or(CcValue::Null, |order| CcValue::Boolean(holds(op, order)))))
        }
        (Value::Text(a), Value::Text(b)) => match op {
            BinaryOp::Add | BinaryOp::Cat => Ok(Value::Text(a + &b)),
            BinaryOp::Like => matches_pattern(&a, &b).map(truth),
            _ => Ok(truth(holds(op, compare_ignoring_case(&a, &b)))),
        },
        (Value::Float(a), Value::Float(b)) => float_operation(types, a, b, status),
        (Value::Currency(a), Value::Float(b)) => {
            check(status)?;
            Ok(truth(holds(op, compare_units(a, b))))
        }
        (Value::Currency(a), Value::Integer(b)) => {
            a.checked_mul(i64::from(b)).map(Value::Currency).ok_or(ERR_OVERFLOW)
        }
        (Value::Currency(a), Value::Currency(b)) => {
            let units = match op {
                BinaryOp::Add => a.checked_add(b),
                BinaryOp::Sub => a.checked_sub(b),
                BinaryOp::Mul => currency_product(a, b),
                _ => return Ok(truth(holds(op, a.cmp(&b)))),
            };
            units.map(Value::Currency).ok_or(ERR_OVERFLOW)
        }
        (Value::Byte(a), Value::Byte(b)) => match whole_operation(op, i64::from(a), i64::from(b))? {
            Whole::Truth(value) => Ok(truth(value)),
            Whole::Bits(bits) => Ok(Value::Byte(bits as u8)),
            Whole::Number(n) => u8::try_from(n).map(Value::Byte).map_err(|_| ERR_OVERFLOW),
        },
        (Value::Integer(a), Value::Integer(b)) => {
            // The remainder is the rest of a quotient that is no Integer. For literals it is
            // worked out beforehand in larger numbers.
            if op == BinaryOp::Mod && (a, b) == (i16::MIN, -1) && !folded {
                return Err(ERR_OVERFLOW);
            }
            match whole_operation(op, i64::from(a), i64::from(b))? {
                Whole::Truth(value) => Ok(truth(value)),
                Whole::Bits(n) | Whole::Number(n) => i16::try_from(n).map(Value::Integer).map_err(|_| ERR_OVERFLOW),
            }
        }
        (Value::Long(a), Value::Long(b)) => {
            if op == BinaryOp::Mod && (a, b) == (i32::MIN, -1) {
                return Err(ERR_OVERFLOW);
            }
            match whole_operation(op, i64::from(a), i64::from(b))? {
                Whole::Truth(value) => Ok(truth(value)),
                Whole::Bits(n) | Whole::Number(n) => i32::try_from(n).map(Value::Long).map_err(|_| ERR_OVERFLOW),
            }
        }
        (Value::Boolean(a), Value::Boolean(b)) => match whole_operation(op, i64::from(a), i64::from(b))? {
            Whole::Truth(value) => Ok(truth(value)),
            // Neither the bits nor the quotient of two Booleans needs more than their 16 bits.
            Whole::Bits(n) | Whole::Number(n) => Ok(Value::Boolean(n as i16)),
        },
        (left, right) => unreachable!("{op:?} of {left:?} and {right:?}"),
    }
}

fn float_operation(types: &BinaryTypes, a: Extended, b: Extended, status: &mut FloatStatus) -> Result<Value, u32> {
    Ok(match types.op {
        BinaryOp::Add => Value::Float(a.add(b, status)),
        BinaryOp::Sub => Value::Float(a.subtract(b, status)),
        BinaryOp::Mul => Value::Float(a.multiply(b, status)),
        BinaryOp::Div => Value::Float(a.divide(b, status)),
        BinaryOp::Pow => {
            let (x, y) = (stored_double(a, status)?, stored_double(b, status)?);
            Value::double(power_of(x, y)?)
        }
        op => {
            check(status)?;
            // Singles and Doubles are compared with no more bits than they have. Beside a Date
            // on the left every bit counts.
            let (a, b) = match types.left {
                ValueType::Single => (a.round_to(SINGLE_BITS), b.round_to(SINGLE_BITS)),
                ValueType::Double => (a.round_to(DOUBLE_BITS), b.round_to(DOUBLE_BITS)),
                _ => (a, b),
            };
            truth(holds(op, a.compare(b).unwrap_or(Ordering::Equal)))
        }
    })
}

/// The result of an operation on two whole numbers.
enum Whole {
    /// A number that must fit the type.
    Number(i64),
    /// Bits, those of a Byte with others above them.
    Bits(i64),
    Truth(bool),
}

fn whole_operation(op: BinaryOp, a: i64, b: i64) -> Result<Whole, u32> {
    Ok(match op {
        BinaryOp::Add => Whole::Number(a + b),
        BinaryOp::Sub => Whole::Number(a - b),
        BinaryOp::Mul => Whole::Number(a * b),
        BinaryOp::IDiv | BinaryOp::Mod if b == 0 => return Err(ERR_DIVISION_BY_ZERO),
        BinaryOp::IDiv => Whole::Number(a / b),
        BinaryOp::Mod => Whole::Number(a % b),
        BinaryOp::And => Whole::Bits(a & b),
        BinaryOp::Or => Whole::Bits(a | b),
        BinaryOp::Xor => Whole::Bits(a ^ b),
        BinaryOp::Eqv => Whole::Bits(!(a ^ b)),
        BinaryOp::Imp => Whole::Bits(!a | b),
        _ => Whole::Truth(holds(op, a.cmp(&b))),
    })
}
