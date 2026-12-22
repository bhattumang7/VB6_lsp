mod common;

use common::*;
use vb6_native::*;

/// Long constant 1, a Long variable (symbol 1) and an Integer constant.
fn one() -> Expr {
    expr(LONG, ExprKind::Integer(1))
}

const ONE: &[u8] = &[0x33, 0x41, 0x01];
/// Reading symbol 1, the first number after the procedure.
const X: &[u8] = &[0x26, 0x14, 0x00, 0x30, 0x41];

fn x() -> Expr {
    read(1, LONG)
}

fn locals() -> Vec<Symbol> {
    vec![variable("x", LONG), variable("y", LONG)]
}

fn code(value: Expr) -> Vec<u8> {
    expression_code(value, locals())
}

fn join(parts: &[&[u8]]) -> Vec<u8> {
    parts.concat()
}

fn boxed(e: Expr) -> Box<Expr> {
    Box::new(e)
}

fn binary(ty: ValueType, op: BinaryOp, short_circuit: bool) -> Expr {
    expr(
        ty,
        ExprKind::Binary {
            op,
            left: boxed(x()),
            right: boxed(one()),
            short_circuit,
        },
    )
}

#[test]
fn constants() {
    assert_eq!(code(one()), ONE);
    assert_eq!(code(int(-1)), [0x33, 0x21, 0x80, 0xff, 0xff, 0xff, 0xff]);
    let currency = ValueType::new(Class::CURRENCY, 8);
    assert_eq!(
        code(expr(currency, ExprKind::Wide(10000))),
        [0x33, 0x80, 0x81, 0x80, 0x10, 0x27, 0, 0, 0, 0, 0, 0]
    );
    let double = ValueType::new(Class::DOUBLE, 8);
    assert_eq!(
        code(expr(double, ExprKind::Float(1.0))),
        [0x33, 0x80, 0xaa, 0, 0, 0, 0, 0, 0, 0, 0x80, 0xff, 0x3f, 0x08, 0x00]
    );
    assert_eq!(code(expr(LONG, ExprKind::Null)), [0x33, 0x41, 0x00]);
    assert_eq!(code(expr(LONG, ExprKind::Empty)), [0u8; 0]);
}

#[test]
fn sizes_in_type_operands() {
    let of_size = |size| {
        let ty = ValueType::new(Class::RECORD, size);
        code(expr(ty, ExprKind::Load(boxed(expr(ty, ExprKind::Empty)))))
    };
    assert_eq!(of_size(7), [0x30, 0x76]);
    assert_eq!(of_size(8), [0x30, 0x80, 0x86]);
    assert_eq!(of_size(0x1f), [0x30, 0x81, 0xf6]);
    assert_eq!(of_size(0x20), [0x30, 0x06, 0x20]);
    assert_eq!(of_size(0x100), [0x30, 0x06, 0x80, 0x00, 0x01, 0x00, 0x00]);
}

#[test]
fn class_codes_in_type_operands() {
    let kinds: Vec<u8> = (0..28)
        .map(|class| {
            let ty = ValueType::new(Class(class), 1);
            let bytes = code(expr(ty, ExprKind::Load(boxed(expr(ty, ExprKind::Empty)))));
            assert_eq!(bytes[0], 0x30);
            bytes[1] & 0x0f
        })
        .collect();
    assert_eq!(
        kinds,
        [0, 0, 7, 1, 1, 2, 1, 2, 1, 2, 5, 5, 5, 1, 0, 6, 3, 6, 6, 6, 6, 0, 3, 3, 0, 0, 1, 0]
    );
}

#[test]
fn every_binary_operator() {
    let ops = [
        (BinaryOp::Add, 0x02),
        (BinaryOp::Subtract, 0x03),
        (BinaryOp::Multiply, 0x04),
        (BinaryOp::Divide, 0x05),
        (BinaryOp::Operator0A, 0x0a),
        (BinaryOp::Operator09, 0x09),
        (BinaryOp::Modulo, 0x06),
        (BinaryOp::IntegerDivide, 0x05),
        (BinaryOp::Or, 0x0c),
        (BinaryOp::Xor, 0x0d),
        (BinaryOp::And, 0x0b),
    ];
    for (op, byte) in ops {
        // As a value, short circuiting makes no difference.
        for short in [false, true] {
            assert_eq!(code(binary(LONG, op, short)), join(&[X, ONE, &[byte]]));
        }
    }
}

#[test]
fn overflow_and_rounding_checks() {
    let mut checked = binary(LONG, BinaryOp::Add, false);
    checked.overflow_checked = true;
    assert_eq!(code(checked.clone()), join(&[X, ONE, &[0x02, 0x59]]));

    let body = vec![stmt(StmtKind::Call(checked))];
    let flags = Flags {
        remove_overflow_checks: true,
        ..Flags::default()
    };
    let files = write_module(&module(body, locals()), flags, b"m.bas");
    let unchecked = join(&[PROLOGUE, X, ONE, &[0x02, 0x4b], EPILOGUE]);
    assert_eq!(files.code.bytes(), unchecked);

    for class in [Class::SINGLE, Class::DOUBLE, Class::DATE] {
        let mut sum = binary(ValueType::new(class, 8), BinaryOp::Add, false);
        sum.overflow_checked = true;
        assert_eq!(code(sum), join(&[X, ONE, &[0x02, 0x59, 0x59]]));
    }
}

#[test]
fn unary_and_logical_forms() {
    let unary = |op| {
        expr(
            LONG,
            ExprKind::Unary {
                op,
                operand: boxed(x()),
            },
        )
    };
    assert_eq!(code(unary(UnaryOp::Not)), join(&[X, &[0x0e]]));
    assert_eq!(code(unary(UnaryOp::Negate)), join(&[X, &[0x08]]));
    assert_eq!(
        code(expr(LONG, ExprKind::Imp(boxed(x()), boxed(one())))),
        join(&[X, &[0x0e], ONE, &[0x0c]])
    );
    assert_eq!(
        code(expr(LONG, ExprKind::Eqv(boxed(x()), boxed(one())))),
        join(&[X, ONE, &[0x0d, 0x0e]])
    );
}

#[test]
fn comparisons_as_values() {
    let ops = [
        (CompareOp::Equal, 0x1f),
        (CompareOp::NotEqual, 0x20),
        (CompareOp::LessOrEqual, 0x21),
        (CompareOp::GreaterOrEqual, 0x23),
        (CompareOp::Less, 0x22),
        (CompareOp::Greater, 0x24),
    ];
    let compare = |ty, op| {
        expr(
            ty,
            ExprKind::Compare {
                op,
                left: boxed(x()),
                right: boxed(one()),
            },
        )
    };
    for (op, byte) in ops {
        assert_eq!(code(compare(LONG, op)), join(&[X, ONE, &[byte, 0x08]]));
    }
    let narrow: [(ValueType, u8); 3] = [
        (BOOLEAN, 0x21),
        (ValueType::new(Class::BYTE, 1), 0x12),
        (INTEGER, 0x21),
    ];
    for (ty, operand) in narrow {
        assert_eq!(
            code(compare(ty, CompareOp::Less)),
            join(&[X, ONE, &[0x22, 0x08, 0x2c, operand, 0x00]])
        );
    }
}

#[test]
fn loads_conversions_and_stores() {
    assert_eq!(
        code(expr(INTEGER, ExprKind::Load(boxed(x())))),
        join(&[X, &[0x30, 0x21]])
    );
    assert_eq!(
        code(expr(INTEGER, ExprKind::Convert(boxed(x())))),
        join(&[X, &[0x2c, 0x21, 0x00]])
    );
    // The stored type is the place's.
    let store = expr(
        INTEGER,
        ExprKind::Store {
            place: boxed(x()),
            value: boxed(one()),
        },
    );
    assert_eq!(
        code(store),
        join(&[&[0x26, 0x14, 0x00], ONE, &[0x32, 0x41]])
    );
    let untyped = expr(
        LONG,
        ExprKind::UntypedStore {
            place: boxed(x()),
            value: boxed(one()),
        },
    );
    assert_eq!(code(untyped), join(&[X, ONE, &[0x32]]));
}

#[test]
fn addresses() {
    let address = |e| expr(LONG, ExprKind::AddressOf(boxed(e)));
    let place: &[u8] = &[0x26, 0x14, 0x00];
    assert_eq!(code(address(x())), place);
    assert_eq!(code(address(expr(LONG, ExprKind::Load(boxed(x()))))), X);
    let moved = expr(
        LONG,
        ExprKind::MoveOut {
            symbol: SymbolId(1),
            thread_relative: false,
        },
    );
    assert_eq!(code(address(moved)), place);
    // Expressions with no address produce nothing.
    assert_eq!(code(address(one())), [0u8; 0]);
}

#[test]
fn members_and_elements() {
    let member = |ty| {
        expr(
            ty,
            ExprKind::Member {
                base: boxed(x()),
                offset: 4,
            },
        )
    };
    assert_eq!(
        code(member(LONG)),
        join(&[X, &[0x33, 0x41, 0x04, 0x27, 0x41, 0x30, 0x41]])
    );
    for class in [Class::ARRAY, Class(19), Class::RECORD] {
        let ty = ValueType::new(class, 4);
        assert_eq!(
            code(member(ty)),
            join(&[X, &[0x33, 0x41, 0x04, 0x27, 0x43, 0x30, 0x46]])
        );
    }
    let element = |untyped| {
        expr(
            LONG,
            ExprKind::Indexed {
                base: boxed(x()),
                offset: boxed(one()),
                untyped,
            },
        )
    };
    let place: &[u8] = &[0x26, 0x14, 0x00];
    assert_eq!(
        code(element(false)),
        join(&[place, ONE, &[0x27, 0x41, 0x30, 0x41]])
    );
    assert_eq!(
        code(element(true)),
        join(&[place, ONE, &[0x28, 0x00, 0x00, 0x30, 0x41]])
    );
    let address = expr(LONG, ExprKind::AddressOf(boxed(element(false))));
    assert_eq!(code(address), join(&[place, ONE, &[0x27, 0x41]]));
}

#[test]
fn sequences() {
    let sequence = |kind, right| {
        expr(
            LONG,
            ExprKind::Sequence {
                kind,
                left: boxed(one()),
                right: boxed(right),
            },
        )
    };
    // As a statement the leading part stands alone.
    for kind in [SequenceKind::Statement, SequenceKind::Address] {
        assert_eq!(code(sequence(kind, x())), join(&[ONE, &[0x4b], X]));
    }
    assert_eq!(
        code(sequence(SequenceKind::Value, x())),
        join(&[ONE, X, &[0x44]])
    );
    // Inside an expression it stays whole.
    let inner = expr(
        LONG,
        ExprKind::Load(boxed(sequence(SequenceKind::Statement, x()))),
    );
    assert_eq!(code(inner), join(&[ONE, X, &[0x44, 0x30, 0x41]]));
    // Wanted as an address, an address-of on the right is looked through.
    let wrapped = expr(LONG, ExprKind::AddressOf(boxed(x())));
    let address = expr(
        LONG,
        ExprKind::AddressOf(boxed(sequence(SequenceKind::Address, wrapped))),
    );
    assert_eq!(code(address), join(&[ONE, &[0x26, 0x14, 0x00, 0x44]]));
}

#[test]
fn conditional_values() {
    let choose = |then: Option<Expr>, otherwise: Option<Expr>| {
        expr(
            LONG,
            ExprKind::Conditional {
                condition: boxed(x()),
                then: then.map(boxed),
                otherwise: otherwise.map(boxed),
            },
        )
    };
    assert_eq!(
        code(choose(Some(one()), None)),
        join(&[X, ONE, &[0x33, 0x07, 0x00, 0x43, 0x42]])
    );
    assert_eq!(
        code(choose(None, Some(one()))),
        join(&[X, &[0x33, 0x07, 0x00], ONE, &[0x43, 0x42]])
    );
}

#[test]
fn moving_a_temporary_out() {
    let moved = expr(
        LONG,
        ExprKind::MoveOut {
            symbol: SymbolId(1),
            thread_relative: false,
        },
    );
    // The new temporary is 0x14, the variable 0x15.
    assert_eq!(
        code(moved),
        [
            0x26, 0x14, 0x00, 0x26, 0x15, 0x00, 0x30, 0x41, 0x32, 0x41, 0x26, 0x15, 0x00, 0x33,
            0x41, 0x00, 0x32, 0x41, 0x44, 0x26, 0x14, 0x00, 0x30, 0x41, 0x44,
        ]
    );
}

#[test]
fn absolute_values() {
    let abs = |ty| expr(ty, ExprKind::Abs(boxed(read(1, ty))));
    let operand = |ty: u8| [0x26, 0x14, 0x00, 0x30, ty];
    let single = ValueType::new(Class::SINGLE, 4);
    assert_eq!(
        code(abs(single)),
        join(&[
            &[0x33, 0x41, 0x11, 0x40, 0x80, 0x85],
            &operand(0x45),
            &[0x2c, 0x80, 0x85, 0x00, 0x55, 0x80, 0x85, 0x4c],
        ])
    );
    let date = ValueType::new(Class::DATE, 8);
    assert_eq!(
        code(abs(date)),
        join(&[
            &[0x33, 0x41, 0x11, 0x40, 0x80, 0x85, 0x26, 0x14, 0x00, 0x30, 0x80, 0x85],
            &[0x55, 0x80, 0x85, 0x4c],
        ])
    );
    assert_eq!(
        code(abs(LONG)),
        join(&[
            &[0x33, 0x41, 0x0f, 0x40, 0x41],
            &operand(0x41),
            &[0x55, 0x41, 0x4c]
        ])
    );
    assert_eq!(
        code(abs(INTEGER)),
        join(&[
            &[0x33, 0x41, 0x0f, 0x40, 0x41],
            &operand(0x21),
            &[0x2c, 0x41, 0x00, 0x55, 0x41, 0x4c, 0x2c, 0x21, 0x00],
        ])
    );
    let currency = ValueType::new(Class::CURRENCY, 8);
    assert_eq!(code(abs(currency)), [0u8; 0]);
}

fn call(target: CallTarget, arguments: Vec<Expr>, through_helper: bool) -> Expr {
    expr(
        LONG,
        ExprKind::Call(Box::new(Call {
            target,
            arguments,
            through_helper,
        })),
    )
}

fn method(calling_convention: u8) -> Symbol {
    let mut symbol = sub("f");
    symbol.kind = SymbolKind::Procedure(Signature {
        calling_convention,
        ..Signature::default()
    });
    symbol
}

#[test]
fn direct_calls_push_arguments_last_first() {
    for (convention, byte) in [(1, 0x00), (4, 0x10), (6, 0x18), (0, 0x10)] {
        let value = call(CallTarget::Direct(SymbolId(1)), vec![one(), int(2)], false);
        assert_eq!(
            expression_code(value, vec![method(convention)]),
            [
                0x26, 0x14, 0x00, 0x3e, 0x41, byte, 0x33, 0x21, 0x02, 0x55, 0x21, 0x33, 0x41, 0x01,
                0x55, 0x41, 0x4c,
            ]
        );
    }
}

#[test]
fn calls_through_an_object() {
    let symbols = || vec![method(4), variable("o", LONG)];
    let object = || boxed(read(2, LONG));
    let target = CallTarget::Virtual {
        method: SymbolId(1),
        object: object(),
        offset: 0x1c,
    };
    assert_eq!(
        expression_code(call(target, Vec::new(), false), symbols()),
        [
            0x33, 0x41, 0x1c, 0x26, 0x14, 0x00, 0x30, 0x41, 0x30, 0x43, 0x30, 0x43, 0x9a, 0x43,
            0x3e, 0x41, 0x10, 0x4c,
        ]
    );
    let target = CallTarget::Method {
        method: SymbolId(1),
        object: object(),
    };
    assert_eq!(
        expression_code(call(target, Vec::new(), true), symbols()),
        [
            0x33, 0x41, 0x80, 0x77, 0x01, 0, 0, 0x40, 0x41, 0x26, 0x14, 0x00, 0x26, 0x15, 0x00,
            0x30, 0x41, 0x30, 0x43, 0x99, 0x43, 0x3e, 0x41, 0x10, 0x4c, 0x55, 0x41, 0x4c,
        ]
    );
}

#[test]
fn helper_calls_ignore_the_wrapping_flag() {
    for through in [false, true] {
        assert_eq!(
            code(call(CallTarget::Helper(0x21), vec![one()], through)),
            join(&[&[0x33, 0x41, 0x21, 0x40, 0x41], ONE, &[0x55, 0x41, 0x4c]])
        );
    }
}
