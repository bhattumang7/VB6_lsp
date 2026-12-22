mod common;

use common::*;
use vb6_native::*;

/// A condition reading the Boolean variable at symbol `n`.
fn flag(n: usize) -> Expr {
    read(n, BOOLEAN)
}

/// The bytes that read a variable numbered `number` of Boolean type.
fn load(number: u8) -> [u8; 5] {
    [0x26, number, 0x00, 0x30, 0x21]
}

fn join(parts: &[&[u8]]) -> Vec<u8> {
    parts.concat()
}

fn variables(count: usize) -> Vec<Symbol> {
    (0..count).map(|_| variable("b", BOOLEAN)).collect()
}

fn run(body: Vec<Stmt>, symbols: Vec<Symbol>) -> Vec<u8> {
    body_code(&module(body, symbols))
}

/// A call statement of a helper, recognisable in the output.
fn helper(number: u32) -> Expr {
    expr(
        LONG,
        ExprKind::Call(Box::new(Call {
            target: CallTarget::Helper(number),
            arguments: Vec::new(),
            through_helper: false,
        })),
    )
}

/// The code of `helper(n)` without the statement end.
fn call(n: u8) -> [u8; 6] {
    [0x33, 0x41, n, 0x40, 0x41, 0x4c]
}

/// The code of the statement `helper(n)`.
fn done(n: u8) -> [u8; 7] {
    [0x33, 0x41, n, 0x40, 0x41, 0x4c, 0x4b]
}

fn action(n: u32) -> Stmt {
    stmt(StmtKind::Call(helper(n)))
}

fn jump(to: u8) -> [u8; 3] {
    [0x3a, to, 0x00]
}

fn here(label: u8) -> [u8; 3] {
    [0x29, label, 0x00]
}

fn unless(label: u8) -> [u8; 3] {
    [0x38, label, 0x00]
}

fn when(label: u8) -> [u8; 3] {
    [0x39, label, 0x00]
}

#[test]
fn simple_statements() {
    let body = vec![
        stmt(StmtKind::Marker),
        stmt(StmtKind::Expression(None)),
        stmt(StmtKind::Expression(Some(helper(1)))),
        action(2),
    ];
    assert_eq!(run(body, Vec::new()), join(&[&done(1), &done(2)]));
}

#[test]
fn a_line_is_noted_when_it_changes() {
    let at = |line| Stmt {
        header: Header {
            line,
            unnumbered: false,
        },
        kind: StmtKind::Expression(None),
    };
    let mut module = module(vec![at(1), at(1), at(0x7e), at(0)], Vec::new());
    module.procedures[0].exit.header.line = 0;
    assert_eq!(
        body_code(&module),
        [0x4f, 0x01, 0x02, 0x4f, 0x01, 0x7f, 0x4f, 0x01, 0x01]
    );
}

#[test]
fn labels_and_jumps() {
    let body = vec![
        stmt(StmtKind::GoTo(SymbolId(1))),
        stmt(StmtKind::Label(SymbolId(1))),
        stmt(StmtKind::GoToUnless {
            condition: flag(2),
            target: SymbolId(1),
        }),
    ];
    let symbols = vec![label(0, None), variable("b", BOOLEAN)];
    // Label 0x14, then the skip label 0x15 before the variable 0x16.
    assert_eq!(
        run(body.clone(), symbols),
        join(&[
            &jump(0x14),
            &here(0x14),
            &load(0x16),
            &when(0x15),
            &jump(0x14),
            &here(0x15),
        ])
    );
    for (address_number, size) in [(0, 1), (10, 4)] {
        let body = vec![stmt(StmtKind::Label(SymbolId(1)))];
        let mut module = module(body, vec![label(address_number, None)]);
        // Recorded lines come with a call that the exit makes.
        module.procedures[0].exit.line_number_cleanup = Some(helper(1));
        let files = build(&module);
        // The label record follows the exit label's.
        assert_eq!(
            files.symbols.bytes()[10..20],
            [0x0d, 0x02, 0x03, 0x03, 0x14, 0x00, 0x20, 0x00, 0x01, size]
        );
    }
}

#[test]
fn block_if_without_arms() {
    let body = vec![stmt(StmtKind::If {
        condition: flag(1),
        body: vec![action(1)],
        arms: Vec::new(),
        end: Header::default(),
    })];
    assert_eq!(
        run(body, variables(1)),
        join(&[&load(0x15), &unless(0x14), &done(1), &here(0x14)])
    );
}

fn arm(condition: Option<Expr>, n: u32) -> IfArm {
    IfArm {
        header: Header::default(),
        condition,
        body: vec![action(n)],
    }
}

#[test]
fn block_if_with_else_if_and_else() {
    let body = vec![stmt(StmtKind::If {
        condition: flag(1),
        body: vec![action(1)],
        arms: vec![arm(Some(flag(2)), 2), arm(None, 3)],
        end: Header::default(),
    })];
    // next 0x14, variable 0x15, end 0x16, next 0x17, variable 0x18.
    assert_eq!(
        run(body, variables(2)),
        join(&[
            &load(0x15),
            &unless(0x14),
            &done(1),
            &jump(0x16),
            &here(0x14),
            &load(0x18),
            &unless(0x17),
            &done(2),
            &jump(0x16),
            &here(0x17),
            &done(3),
            &here(0x16),
        ])
    );
}

#[test]
fn last_else_if_jumps_straight_to_the_end() {
    let body = vec![stmt(StmtKind::If {
        condition: flag(1),
        body: Vec::new(),
        arms: vec![arm(Some(flag(2)), 2)],
        end: Header::default(),
    })];
    assert_eq!(
        run(body, variables(2)),
        join(&[
            &load(0x15),
            &unless(0x14),
            &jump(0x16),
            &here(0x14),
            &load(0x17),
            &unless(0x16),
            &done(2),
            &here(0x16),
        ])
    );
}

#[test]
fn counted_loop_with_an_exit() {
    let exit = stmt(StmtKind::ExitLoop {
        id: LoopId(7),
        before: Some(helper(9)),
    });
    let body = vec![stmt(StmtKind::For {
        id: LoopId(7),
        init: Box::new(helper(1)),
        step: Box::new(helper(2)),
        condition: Box::new(flag(1)),
        body: vec![exit],
        end: Header::default(),
    })];
    // top 0x14, test 0x15, exit 0x16, variable 0x17.
    assert_eq!(
        run(body, variables(1)),
        join(&[
            &done(1),
            &jump(0x15),
            &here(0x14),
            &done(2),
            &here(0x15),
            &load(0x17),
            &unless(0x16),
            &done(9),
            &jump(0x16),
            &jump(0x14),
            &here(0x16),
        ])
    );
}

#[test]
fn loop_slots_have_their_sizes() {
    let body = vec![stmt(StmtKind::Do {
        id: LoopId(0),
        body: Vec::new(),
        end: Header::default(),
    })];
    let files = build(&module(body, Vec::new()));
    assert_eq!(
        files.symbols.bytes()[12..28],
        [3, 3, 0x14, 0, 0x24, 0, 1, 2, 3, 3, 0x15, 0, 0x24, 0, 1, 1]
    );
}

#[test]
fn runtime_loop() {
    for prepare in [None, Some(Box::new(helper(3)))] {
        let has_prepare = prepare.is_some();
        let body = vec![stmt(StmtKind::RuntimeFor {
            id: LoopId(0),
            init: Box::new(helper(1)),
            prepare,
            advance: Box::new(helper(2)),
            body: vec![action(4)],
            end: Header::default(),
        })];
        // flag 0x14, top 0x15, test 0x16, exit 0x17.
        let prepared: &[u8] = if has_prepare { &done(3) } else { &[] };
        assert_eq!(
            run(body, Vec::new()),
            join(&[
                &[0x26, 0x14, 0x00],
                &call(1),
                &[0x32, 0x41, 0x4b],
                prepared,
                &jump(0x16),
                &here(0x15),
                &done(4),
                &[0x26, 0x14, 0x00],
                &call(2),
                &[0x32, 0x41, 0x4b],
                &here(0x16),
                &[0x26, 0x14, 0x00, 0x30, 0x41],
                &when(0x15),
                &here(0x17),
            ])
        );
    }
}

#[test]
fn loops_tested_at_the_top_the_bottom_or_not_at_all() {
    let top_tested = stmt(StmtKind::While {
        id: LoopId(0),
        condition: flag(1),
        body: vec![action(1)],
        end: Header::default(),
    });
    assert_eq!(
        run(vec![top_tested], variables(1)),
        join(&[
            &here(0x14),
            &load(0x16),
            &unless(0x15),
            &done(1),
            &jump(0x14),
            &here(0x15),
        ])
    );
    let bottom_tested = stmt(StmtKind::LoopWhile {
        id: LoopId(0),
        condition: flag(1),
        body: vec![action(1)],
        end: Header::default(),
    });
    assert_eq!(
        run(vec![bottom_tested], variables(1)),
        join(&[&here(0x14), &done(1), &load(0x16), &when(0x14), &here(0x15),])
    );
    let exit = stmt(StmtKind::ExitLoop {
        id: LoopId(0),
        before: None,
    });
    let untested = stmt(StmtKind::Do {
        id: LoopId(0),
        body: vec![exit],
        end: Header::default(),
    });
    assert_eq!(
        run(vec![untested], Vec::new()),
        join(&[&here(0x14), &jump(0x15), &jump(0x14), &here(0x15)])
    );
}

fn switch(selector: Expr, arms: Vec<SwitchArm>) -> Stmt {
    stmt(StmtKind::Switch {
        selector,
        arms,
        end: Header::default(),
    })
}

fn case(values: &[i32], n: u32) -> SwitchArm {
    SwitchArm {
        header: Header::default(),
        is_else: false,
        values: values.to_vec(),
        body: vec![action(n)],
    }
}

#[test]
fn selection_table() {
    let mut other = case(&[99], 3);
    other.is_else = true;
    let arms = vec![case(&[5, -1], 1), other, case(&[2], 2)];
    // table 0x14, end 0x15, the variable 0x16, arms 0x17..0x19.
    assert_eq!(
        run(vec![switch(flag(1), arms)], variables(1)),
        join(&[
            &load(0x16),
            &[0x2c, 0x41, 0x00, 0x3b, 0x14, 0x00],
            &here(0x17),
            &done(1),
            &jump(0x15),
            &here(0x18),
            &done(3),
            &jump(0x15),
            &here(0x19),
            &done(2),
            &jump(0x15),
            &[0x26, 0x14, 0x00, 0x3c, 0x21, 0x18, 0x00],
            &[0x33, 0x41, 0x80, 0xff, 0xff, 0xff, 0xff, 0x3d, 0x17, 0x00],
            &[0x33, 0x41, 0x02, 0x3d, 0x19, 0x00],
            &[0x33, 0x41, 0x05, 0x3d, 0x17, 0x00],
            &[0x4c],
            &here(0x15),
        ])
    );
}

#[test]
fn long_selector_without_case_else() {
    let arms = vec![case(&[1], 1)];
    assert_eq!(
        run(vec![switch(read(1, LONG), arms)], vec![variable("n", LONG)]),
        join(&[
            &[0x26, 0x16, 0x00, 0x30, 0x41, 0x3b, 0x14, 0x00],
            &here(0x17),
            &done(1),
            &jump(0x15),
            &[0x26, 0x14, 0x00, 0x3c, 0x41, 0x15, 0x00],
            &[0x33, 0x41, 0x01, 0x3d, 0x17, 0x00, 0x4c],
            &here(0x15),
        ])
    );
}

#[test]
fn leaving_the_procedure() {
    let body = vec![
        stmt(StmtKind::ExitProcedure { before: None }),
        stmt(StmtKind::ExitProcedure {
            before: Some(helper(1)),
        }),
    ];
    assert_eq!(
        run(body, Vec::new()),
        join(&[&jump(0x12), &done(1), &jump(0x12)])
    );
}

fn boolean(op: BinaryOp, left: Expr, right: Expr, short_circuit: bool) -> Expr {
    expr(
        BOOLEAN,
        ExprKind::Binary {
            op,
            left: Box::new(left),
            right: Box::new(right),
            short_circuit,
        },
    )
}

fn not(operand: Expr) -> Expr {
    expr(
        operand.ty,
        ExprKind::Unary {
            op: UnaryOp::Not,
            operand: Box::new(operand),
        },
    )
}

/// The code of `GoToUnless condition`: the skip label is 0x14 (temporary
/// labels made inside the condition follow) and the target 0x13 stands for the
/// procedure's own number.
fn branch(condition: Expr, symbols: Vec<Symbol>) -> Vec<u8> {
    let body = vec![stmt(StmtKind::GoToUnless {
        condition,
        target: SymbolId(0),
    })];
    let mut code = run(body, symbols);
    assert_eq!(
        code.split_off(code.len() - 6),
        join(&[&jump(0x13), &here(0x14)])
    );
    code
}

#[test]
fn conditions_with_not() {
    // A Boolean operand reverses the jump.
    assert_eq!(
        branch(not(flag(1)), variables(1)),
        join(&[&load(0x15), &unless(0x14)])
    );
    assert_eq!(
        branch(not(not(flag(1))), variables(1)),
        join(&[&load(0x15), &when(0x14)])
    );
    assert_eq!(
        branch(not(read(1, LONG)), vec![variable("n", LONG)]),
        join(&[&[0x26, 0x15, 0x00, 0x30, 0x41, 0x0e], &when(0x14)])
    );
}

#[test]
fn conditions_with_and_or() {
    let both = |op| boolean(op, flag(1), flag(2), false);
    // Boolean operands are combined through the other operator.
    for (op, combined) in [(BinaryOp::And, 0x0c), (BinaryOp::Or, 0x0b)] {
        assert_eq!(
            branch(both(op), variables(2)),
            join(&[
                &load(0x15),
                &[0x1a],
                &load(0x16),
                &[0x1a, combined, 0x1a],
                &when(0x14),
            ])
        );
    }
    let mixed = |op| boolean(op, flag(1), read(2, LONG), false);
    for (op, byte) in [(BinaryOp::And, 0x0b), (BinaryOp::Or, 0x0c)] {
        assert_eq!(
            branch(mixed(op), vec![variable("b", BOOLEAN), variable("n", LONG)]),
            join(&[
                &load(0x15),
                &[0x26, 0x16, 0x00, 0x30, 0x41, byte],
                &when(0x14),
            ])
        );
    }
}

#[test]
fn short_circuit_conditions_jump_from_each_side() {
    // Jumping when true: `Or` leaves from either side.
    assert_eq!(
        branch(boolean(BinaryOp::Or, flag(1), flag(2), true), variables(2)),
        join(&[&load(0x15), &when(0x14), &load(0x16), &when(0x14)])
    );
    // `And` needs a label to skip the second side.
    assert_eq!(
        branch(boolean(BinaryOp::And, flag(1), flag(2), true), variables(2)),
        join(&[
            &load(0x16),
            &unless(0x15),
            &load(0x17),
            &when(0x14),
            &here(0x15),
        ])
    );
    // Under a `Not` the wanted outcome is reversed, so `And` leaves early.
    assert_eq!(
        branch(
            not(boolean(BinaryOp::And, flag(1), flag(2), true)),
            variables(2)
        ),
        join(&[&load(0x15), &unless(0x14), &load(0x16), &unless(0x14)])
    );
}

#[test]
fn short_circuit_inside_a_comparison_is_materialised() {
    let inner = |op| boolean(op, flag(1), flag(2), true);
    for (op, byte) in [(BinaryOp::Or, 0x1b), (BinaryOp::And, 0x1c)] {
        let condition = expr(
            BOOLEAN,
            ExprKind::Compare {
                op: CompareOp::NotEqual,
                left: Box::new(inner(op)),
                right: Box::new(int(0)),
            },
        );
        assert_eq!(
            branch(condition, variables(2)),
            join(&[&load(0x15), &load(0x16), &[byte], &when(0x14)])
        );
    }
}

#[test]
fn comparisons_as_conditions() {
    let compare = |op, value| {
        expr(
            BOOLEAN,
            ExprKind::Compare {
                op,
                left: Box::new(flag(1)),
                right: Box::new(int(value)),
            },
        )
    };
    assert_eq!(
        branch(compare(CompareOp::Equal, 0), variables(1)),
        join(&[&load(0x15), &[0x1a], &when(0x14)])
    );
    assert_eq!(
        branch(compare(CompareOp::Equal, 1), variables(1)),
        join(&[&load(0x15), &[0x33, 0x21, 0x01, 0x1f], &when(0x14)])
    );
    assert_eq!(
        branch(compare(CompareOp::Less, 0), variables(1)),
        join(&[&load(0x15), &[0x33, 0x21, 0x00, 0x22], &when(0x14)])
    );
}
