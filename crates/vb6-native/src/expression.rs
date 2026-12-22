//! Instructions of the code file for expressions, conditions and calls.

use crate::declarations::convention_code;
use crate::procedure::Body;
use crate::stream::extended;
use crate::tree::{
    BinaryOp, Call, CallTarget, Class, CompareOp, Expr, ExprKind, SequenceKind, SymbolId,
    SymbolKind, UnaryOp, ValueType,
};

const LONG: ValueType = ValueType::new(Class::LONG, 4);

fn binary_code(op: BinaryOp) -> u8 {
    match op {
        BinaryOp::Add => 0x02,
        BinaryOp::Subtract => 0x03,
        BinaryOp::Multiply => 0x04,
        BinaryOp::Divide | BinaryOp::IntegerDivide => 0x05,
        BinaryOp::Operator0A => 0x0a,
        BinaryOp::Operator09 => 0x09,
        BinaryOp::Modulo => 0x06,
        BinaryOp::Or => 0x0c,
        BinaryOp::Xor => 0x0d,
        BinaryOp::And => 0x0b,
    }
}

fn compare_code(op: CompareOp) -> u8 {
    match op {
        CompareOp::Equal => 0x1f,
        CompareOp::NotEqual => 0x20,
        CompareOp::LessOrEqual => 0x21,
        CompareOp::GreaterOrEqual => 0x23,
        CompareOp::Less => 0x22,
        CompareOp::Greater => 0x24,
    }
}

impl Body<'_, '_> {
    /// An instruction byte; these are counted per procedure.
    pub(crate) fn op(&mut self, code: u8) {
        self.instructions += 1;
        self.w.out.code.byte(code);
    }

    pub(crate) fn raw(&mut self, byte: u8) {
        self.w.out.code.byte(byte);
    }

    pub(crate) fn id(&mut self, number: u32) {
        self.w.out.code.id(number);
    }

    pub(crate) fn short(&mut self, value: u32) {
        self.w.out.code.short(value);
    }

    pub(crate) fn op_id(&mut self, code: u8, number: u32) {
        self.op(code);
        self.id(number);
    }

    /// The operand naming a type: kind and size, long sizes separately.
    pub(crate) fn typed(&mut self, ty: ValueType) {
        let mut code = crate::writer::kind_code(ty.class);
        let mut size = ty.size;
        if size < 0x20 {
            code |= size << 4;
            size = 0;
        }
        self.short(code);
        if size != 0 {
            self.w.out.code.signed(size as i32);
        }
    }

    pub(crate) fn op_typed(&mut self, code: u8, ty: ValueType) {
        self.op(code);
        self.typed(ty);
    }

    /// Pushes a small integer constant.
    pub(crate) fn constant(&mut self, value: i32) {
        self.op(0x33);
        self.raw(0x41);
        self.w.out.code.signed(value);
    }

    /// An expression used as a statement.
    pub(crate) fn statement(&mut self, expr: &Expr) {
        self.list(expr);
        self.op(0x4b);
    }

    /// Runs the leading parts of a statement sequence and leaves the last.
    fn list(&mut self, mut expr: &Expr) {
        while let ExprKind::Sequence { kind, left, right } = &expr.kind {
            if *kind == SequenceKind::Value {
                break;
            }
            self.statement(left);
            expr = right;
        }
        self.value(expr);
    }

    fn checks(&mut self, expr: &Expr) {
        if !self.w.flags.remove_overflow_checks && expr.overflow_checked {
            self.op(0x59);
        }
        if matches!(expr.class, Class::SINGLE | Class::DOUBLE | Class::DATE) {
            self.op(0x59);
        }
    }

    fn operator(&mut self, expr: &Expr, left: &Expr, right: Option<&Expr>, code: u8) {
        self.value(left);
        if let Some(right) = right {
            self.value(right);
        }
        self.op(code);
        self.checks(expr);
    }

    fn static_base(&mut self, thread_relative: bool) {
        if let (true, Some(base)) = (thread_relative, self.static_base) {
            self.op_id(0x26, base);
            self.op_typed(0x30, LONG);
            self.op(0x02);
        }
    }

    fn symbol_address(&mut self, symbol: SymbolId) {
        let number = self.w.symbol_number(symbol);
        self.op_id(0x26, number);
    }

    /// The value of an expression.
    pub(crate) fn value(&mut self, expr: &Expr) {
        match &expr.kind {
            ExprKind::Integer(value) => {
                self.op_typed(0x33, expr.ty);
                self.w.out.code.signed(*value);
            }
            ExprKind::Wide(value) => {
                self.op_typed(0x33, expr.ty);
                self.w.out.code.wide(*value);
            }
            ExprKind::Float(value) => {
                self.op(0x33);
                self.short(0xaa);
                self.w.out.code.raw(&extended(*value));
                self.w.out.code.word(expr.ty.size as u16);
            }
            ExprKind::Constant(name) => {
                let number = self.w.external_number(*name);
                self.op_id(0x26, number);
            }
            ExprKind::Data {
                name,
                thread_relative,
            } => {
                let number = self.w.external_number(*name);
                self.op_id(0x26, number);
                self.static_base(*thread_relative);
            }
            ExprKind::Null => self.constant(0),
            ExprKind::Empty => {}
            ExprKind::Variable {
                symbol,
                thread_relative,
            } => {
                self.symbol_address(*symbol);
                self.static_base(*thread_relative);
                self.op_typed(0x30, expr.ty);
            }
            ExprKind::Member { base, offset } => {
                self.member_address(expr, base, *offset);
                self.op_typed(0x30, expr.ty);
            }
            ExprKind::MoveOut { symbol, .. } => self.move_out(*symbol, expr.ty),
            ExprKind::AddressOf(inner) => self.address(inner),
            ExprKind::Load(inner) => {
                self.value(inner);
                self.op_typed(0x30, expr.ty);
            }
            ExprKind::Convert(inner) => {
                self.value(inner);
                self.op_typed(0x2c, expr.ty);
                self.raw(0);
            }
            ExprKind::Abs(inner) => self.absolute(inner),
            ExprKind::Unary { op, operand } => {
                let code = match op {
                    UnaryOp::Not => 0x0e,
                    UnaryOp::Negate => 0x08,
                };
                self.operator(expr, operand, None, code);
            }
            ExprKind::Binary {
                op, left, right, ..
            } => self.operator(expr, left, Some(right), binary_code(*op)),
            ExprKind::Imp(left, right) => {
                self.value(left);
                self.op(0x0e);
                self.value(right);
                self.op(0x0c);
            }
            ExprKind::Eqv(left, right) => {
                self.value(left);
                self.value(right);
                self.op(0x0d);
                self.op(0x0e);
            }
            ExprKind::Compare { op, left, right } => {
                self.value(left);
                self.value(right);
                self.op(compare_code(*op));
                self.op(0x08);
                if matches!(expr.class, Class::BOOLEAN | Class::BYTE | Class::INTEGER) {
                    self.op_typed(0x2c, expr.ty);
                    self.raw(0);
                }
            }
            ExprKind::Store { place, value } => {
                self.address(place);
                self.value(value);
                self.op_typed(0x32, place.ty);
            }
            ExprKind::UntypedStore { place, value } => {
                self.operator(expr, place, Some(value), 0x32);
            }
            ExprKind::Sequence { left, right, .. } => {
                self.operator(expr, left, Some(right), 0x44);
            }
            ExprKind::Indexed {
                base,
                offset,
                untyped,
            } => {
                self.indexed_address(expr, base, offset, *untyped);
                self.op_typed(0x30, expr.ty);
            }
            ExprKind::Conditional {
                condition,
                then,
                otherwise,
            } => {
                self.condition(condition);
                for branch in [then, otherwise] {
                    match branch {
                        Some(value) => self.value(value),
                        None => {
                            self.op(0x33);
                            self.raw(7);
                            self.w.out.code.signed(0);
                        }
                    }
                }
                self.op(0x43);
                self.op(0x42);
            }
            ExprKind::Call(call) => self.call(call, expr.ty),
        }
    }

    /// The address an expression stands for. Expressions that have none
    /// produce nothing.
    fn address(&mut self, expr: &Expr) {
        match &expr.kind {
            ExprKind::Load(inner) => self.value(inner),
            ExprKind::Sequence {
                kind: SequenceKind::Address,
                left,
                right,
            } => {
                self.value(left);
                match &right.kind {
                    ExprKind::AddressOf(inner) => self.address(inner),
                    _ => self.address(right),
                }
                self.op(0x44);
            }
            ExprKind::Indexed {
                base,
                offset,
                untyped,
            } => self.indexed_address(expr, base, offset, *untyped),
            ExprKind::Variable {
                symbol,
                thread_relative,
            }
            | ExprKind::MoveOut {
                symbol,
                thread_relative,
            } => {
                self.symbol_address(*symbol);
                self.static_base(*thread_relative);
            }
            ExprKind::Member { base, offset } => self.member_address(expr, base, *offset),
            ExprKind::Data { .. } => self.value(expr),
            _ => {}
        }
    }

    fn member_address(&mut self, expr: &Expr, base: &Expr, offset: i32) {
        self.value(base);
        self.constant(offset);
        self.op(0x27);
        if (18..=20).contains(&expr.class.0) {
            self.short(0x43);
        } else {
            self.typed(expr.ty);
        }
    }

    fn indexed_address(&mut self, expr: &Expr, base: &Expr, offset: &Expr, untyped: bool) {
        self.address(base);
        self.value(offset);
        if untyped {
            self.op_id(0x28, 0);
        } else {
            self.op_typed(0x27, expr.ty);
        }
    }

    fn move_out(&mut self, symbol: SymbolId, ty: ValueType) {
        let temporary = self.w.temporary(ty, 0);
        self.op_id(0x26, temporary);
        self.symbol_address(symbol);
        self.op_typed(0x30, ty);
        self.op_typed(0x32, ty);
        self.symbol_address(symbol);
        self.op_typed(0x33, ty);
        self.w.out.code.signed(0);
        self.op_typed(0x32, ty);
        self.op(0x44);
        self.op_id(0x26, temporary);
        self.op_typed(0x30, ty);
        self.op(0x44);
    }

    fn absolute(&mut self, operand: &Expr) {
        let (routine, ty, narrow) = match operand.class {
            Class::SINGLE | Class::DOUBLE | Class::DATE => (
                0x11,
                ValueType::new(Class::DOUBLE, 8),
                operand.class == Class::SINGLE,
            ),
            Class::LONG | Class::INTEGER | Class::BOOLEAN => {
                (0x0f, LONG, operand.class == Class::INTEGER)
            }
            _ => return,
        };
        self.constant(routine);
        self.op_typed(0x40, ty);
        self.value(operand);
        if narrow {
            self.op_typed(0x2c, ty);
            self.raw(0);
        }
        self.op_typed(0x55, ty);
        self.op(0x4c);
        if operand.class == Class::INTEGER {
            self.op_typed(0x2c, ValueType::new(Class::INTEGER, 2));
            self.raw(0);
        }
    }

    fn arguments(&mut self, arguments: &[Expr]) {
        for argument in arguments.iter().rev() {
            self.value(argument);
            self.op_typed(0x55, argument.ty);
        }
    }

    fn call(&mut self, call: &Call, ty: ValueType) {
        let helper = matches!(call.target, CallTarget::Helper(_));
        if call.through_helper && !helper {
            self.constant(0x177);
            self.op_typed(0x40, ty);
        }
        let method = match &call.target {
            CallTarget::Helper(number) => {
                self.constant(*number as i32);
                self.op_typed(0x40, ty);
                self.arguments(&call.arguments);
                self.op(0x4c);
                return;
            }
            CallTarget::Direct(method) => {
                self.symbol_address(*method);
                *method
            }
            CallTarget::Virtual {
                method,
                object,
                offset,
            } => {
                self.constant(i32::from(*offset));
                self.value(object);
                for code in [0x30, 0x30, 0x9a] {
                    self.op(code);
                    self.short(0x43);
                }
                *method
            }
            CallTarget::Method { method, object } => {
                self.symbol_address(*method);
                self.value(object);
                for code in [0x30, 0x99] {
                    self.op(code);
                    self.short(0x43);
                }
                *method
            }
        };
        let SymbolKind::Procedure(signature) = &self.w.module.symbols[method.0].kind else {
            panic!("symbol {} is called but is not a procedure", method.0);
        };
        self.op_typed(0x3e, ty);
        self.raw(convention_code(signature.calling_convention));
        self.arguments(&call.arguments);
        self.op(0x4c);
        if call.through_helper {
            self.op_typed(0x55, ty);
            self.op(0x4c);
        }
    }

    /// An expression deciding a branch.
    fn condition(&mut self, expr: &Expr) {
        match &expr.kind {
            ExprKind::Unary {
                op: UnaryOp::Not,
                operand,
            } => {
                if operand.class == Class::BOOLEAN {
                    self.condition(operand);
                    self.op(0x1a);
                } else {
                    self.value(operand);
                    self.op(0x0e);
                }
            }
            ExprKind::Binary {
                op: op @ (BinaryOp::And | BinaryOp::Or),
                left,
                right,
                short_circuit,
            } => {
                let or = *op == BinaryOp::Or;
                if *short_circuit {
                    self.condition(left);
                    self.condition(right);
                    self.op(if or { 0x1b } else { 0x1c });
                } else if left.class == Class::BOOLEAN && right.class == Class::BOOLEAN {
                    // Written through the other operator with all sides negated.
                    self.condition(left);
                    self.op(0x1a);
                    self.condition(right);
                    self.op(0x1a);
                    self.op(if or { 0x0b } else { 0x0c });
                    self.op(0x1a);
                } else {
                    self.value(left);
                    self.value(right);
                    self.op(binary_code(*op));
                }
            }
            ExprKind::Compare { op, left, right } => {
                let equality = matches!(op, CompareOp::Equal | CompareOp::NotEqual);
                if equality && matches!(right.kind, ExprKind::Integer(0)) {
                    self.condition(left);
                    if *op == CompareOp::Equal {
                        self.op(0x1a);
                    }
                } else {
                    self.value(left);
                    self.value(right);
                    self.op(compare_code(*op));
                }
            }
            _ => self.list(expr),
        }
    }

    /// Jumps to `label` when the condition equals `when`.
    pub(crate) fn jump(&mut self, mut condition: &Expr, mut when: bool, label: u32) {
        loop {
            while let ExprKind::Unary {
                op: UnaryOp::Not,
                operand,
            } = &condition.kind
            {
                if operand.class != Class::BOOLEAN {
                    break;
                }
                when = !when;
                condition = operand;
            }
            let ExprKind::Binary {
                op: op @ (BinaryOp::And | BinaryOp::Or),
                left,
                right,
                short_circuit: true,
            } = &condition.kind
            else {
                break;
            };
            // `And` jumps on false and `Or` on true from either side.
            if when == (*op == BinaryOp::Or) {
                self.jump(left, when, label);
                condition = right;
            } else {
                let over = self.w.slot(1, 0x24);
                self.jump(left, !when, over);
                self.jump(right, when, label);
                self.op_id(0x29, over);
                return;
            }
        }
        self.condition(condition);
        self.op_id(if when { 0x39 } else { 0x38 }, label);
    }
}
