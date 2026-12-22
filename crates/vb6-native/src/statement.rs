//! Instructions of the code file for statements.

use std::collections::HashMap;

use crate::procedure::{Body, Event};
use crate::sort::sort_cases;
use crate::tree::{
    Class, Header, LoopId, Stmt, StmtKind, SwitchArm, SymbolId, SymbolKind, ValueType,
};

const LONG: ValueType = ValueType::new(Class::LONG, 4);

/// The exit labels of the loops being written.
pub(crate) type Loops = HashMap<LoopId, u32>;

impl Body<'_, '_> {
    /// Notes the source line when it differs from the last one.
    pub(crate) fn line(&mut self, line: u16) {
        if self.current_line != Some(line) {
            self.current_line = Some(line);
            self.raw(0x4f);
            self.raw(1);
            let number = u32::from(line) + 1 + self.w.module.line_offset;
            self.w.out.code.compact(number as i32);
        }
    }

    /// Numbers a statement for resuming and line reporting. `number` is what
    /// an earlier visit assigned; `executable` statements also store it.
    pub(crate) fn track(
        &mut self,
        header: Header,
        executable: bool,
        number: Option<u16>,
    ) -> Option<u16> {
        let resume = self.tables.resume.is_some();
        if (!resume && self.tables.line_words.is_none())
            || header.unnumbered
            || (!resume && !executable)
        {
            return number;
        }
        let number = match number {
            Some(number) => number,
            None => {
                self.statements += 1;
                let number = self.statements;
                let mut label = None;
                if resume {
                    let id = self.w.slot(4, 0x24);
                    self.op_id(0x29, id);
                    label = Some(id);
                }
                self.events.push(Event::Statement { label });
                number
            }
        };
        if executable {
            self.frame_field(0x1c, Class::LONG, false);
            self.constant(i32::from(number));
            self.op_typed(0x32, LONG);
            self.op(0x4b);
        }
        Some(number)
    }

    /// The line and number of a statement that only marks a position.
    fn mark(&mut self, header: Header) -> Option<u16> {
        self.line(header.line);
        self.track(header, false, None)
    }

    pub(crate) fn statements(&mut self, body: &[Stmt]) {
        for statement in body {
            self.stmt(statement);
        }
    }

    fn label_number(&mut self, label: SymbolId) -> u32 {
        self.w.symbol_number(label)
    }

    fn label_slot(&mut self, size: u8) -> u32 {
        self.w.slot(size, 0x24)
    }

    fn jump_to(&mut self, label: u32) {
        self.op_id(0x3a, label);
    }

    fn define(&mut self, label: u32) {
        self.op_id(0x29, label);
    }

    fn stmt(&mut self, statement: &Stmt) {
        let header = statement.header;
        self.line(header.line);
        match &statement.kind {
            StmtKind::Marker => {
                self.track(header, false, None);
            }
            StmtKind::Expression(expr) => {
                self.track(header, true, None);
                if let Some(expr) = expr {
                    self.statement(expr);
                }
            }
            StmtKind::Call(expr) => {
                self.track(header, true, None);
                self.statement(expr);
            }
            StmtKind::Label(symbol) => {
                // A label's number applies from its own statement on.
                self.events.push(Event::Label(*symbol));
                self.track(header, false, None);
                let SymbolKind::Label(label) = self.w.module.symbols[symbol.0].kind else {
                    panic!("symbol {} is placed as a label but is not one", symbol.0);
                };
                let number = self.label_number(*symbol);
                self.define(number);
                let size = if label.address_number != 0 { 4 } else { 1 };
                self.w.identifier(number, 0x20, size);
            }
            StmtKind::GoTo(target) => {
                self.track(header, false, None);
                let number = self.label_number(*target);
                self.jump_to(number);
            }
            StmtKind::GoToUnless { condition, target } => {
                self.track(header, true, None);
                let over = self.label_slot(1);
                self.jump(condition, true, over);
                let number = self.label_number(*target);
                self.jump_to(number);
                self.define(over);
            }
            StmtKind::If {
                condition,
                body,
                arms,
                end,
            } => {
                self.track(header, true, None);
                let mut next = self.label_slot(1);
                self.jump(condition, false, next);
                self.statements(body);
                let next_header = |at: usize| arms.get(at).map_or(*end, |arm| arm.header);
                let mut number = self.mark(next_header(0));
                if !arms.is_empty() {
                    let done = self.label_slot(1);
                    for (at, arm) in arms.iter().enumerate() {
                        self.jump_to(done);
                        self.define(next);
                        next = done;
                        if let Some(condition) = &arm.condition {
                            if at + 1 < arms.len() {
                                next = self.label_slot(1);
                            }
                            self.track(arm.header, true, number);
                            self.jump(condition, false, next);
                        }
                        self.statements(&arm.body);
                        number = self.mark(next_header(at + 1));
                    }
                }
                self.define(next);
            }
            StmtKind::For {
                id,
                init,
                step,
                condition,
                body,
                end,
            } => {
                self.track(header, true, None);
                let top = self.label_slot(2);
                let test = self.label_slot(1);
                let exit = self.label_slot(1);
                self.statement(init);
                self.jump_to(test);
                self.line(body.first().map_or(end.line, |first| first.header.line));
                self.define(top);
                self.statement(step);
                self.define(test);
                self.jump(condition, false, exit);
                self.loops.insert(*id, exit);
                self.statements(body);
                self.line(end.line);
                self.track(*end, true, None);
                self.jump_to(top);
                self.define(exit);
            }
            StmtKind::RuntimeFor {
                id,
                init,
                prepare,
                advance,
                body,
                end,
            } => {
                self.track(header, true, None);
                let flag = self.w.temporary(LONG, 0);
                let top = self.label_slot(2);
                let test = self.label_slot(1);
                let exit = self.label_slot(1);
                self.op_id(0x26, flag);
                self.value(init);
                self.op(0x32);
                self.raw(0x41);
                self.op(0x4b);
                if let Some(prepare) = prepare {
                    self.statement(prepare);
                }
                self.jump_to(test);
                self.define(top);
                self.loops.insert(*id, exit);
                self.statements(body);
                self.line(end.line);
                self.track(*end, true, None);
                self.op_id(0x26, flag);
                self.value(advance);
                self.op(0x32);
                self.raw(0x41);
                self.op(0x4b);
                self.define(test);
                self.op_id(0x26, flag);
                self.op(0x30);
                self.raw(0x41);
                self.op_id(0x39, top);
                self.define(exit);
            }
            StmtKind::While {
                id,
                condition,
                body,
                end,
            } => {
                let top = self.label_slot(2);
                let exit = self.label_slot(1);
                self.define(top);
                self.track(header, true, None);
                self.jump(condition, false, exit);
                self.loops.insert(*id, exit);
                self.statements(body);
                self.mark(*end);
                self.jump_to(top);
                self.define(exit);
            }
            StmtKind::Do { id, body, end } => {
                let top = self.label_slot(2);
                let exit = self.label_slot(1);
                self.define(top);
                self.track(header, false, None);
                self.loops.insert(*id, exit);
                self.statements(body);
                self.mark(*end);
                self.jump_to(top);
                self.define(exit);
            }
            StmtKind::LoopWhile {
                id,
                condition,
                body,
                end,
            } => {
                let top = self.label_slot(2);
                let exit = self.label_slot(1);
                self.define(top);
                self.track(header, false, None);
                self.loops.insert(*id, exit);
                self.statements(body);
                self.track(*end, true, None);
                self.jump(condition, true, top);
                self.define(exit);
            }
            StmtKind::Switch {
                selector,
                arms,
                end,
            } => {
                self.track(header, true, None);
                self.switch(selector, arms, *end);
            }
            StmtKind::ExitLoop { id, before } => {
                self.track(header, false, None);
                if let Some(before) = before {
                    self.statement(before);
                }
                let exit = *self.loops.get(id).expect("exit from an enclosing loop");
                self.jump_to(exit);
            }
            StmtKind::ExitProcedure { before } => {
                self.track(header, false, None);
                if let Some(before) = before {
                    self.statement(before);
                }
                self.jump_to(self.exit_label);
            }
            StmtKind::OnError {
                call,
                target,
                resume_next,
                clear,
                reset: _,
            } => {
                self.track(header, true, None);
                self.statement(call);
                if !resume_next && !clear {
                    self.raw(0x4f);
                    self.raw(0x25);
                    let number = match target {
                        Some(target) => self.label_number(*target),
                        None => self.status_handler.unwrap_or(0),
                    };
                    self.id(number);
                }
            }
            StmtKind::Resume {
                call,
                target,
                next: _,
            } => {
                self.track(header, true, None);
                self.statement(call);
                if let Some(target) = target {
                    let number = self.label_number(*target);
                    self.jump_to(number);
                }
            }
        }
    }

    fn switch(&mut self, selector: &crate::tree::Expr, arms: &[SwitchArm], end: Header) {
        assert!(!arms.is_empty(), "a selection has at least one arm");
        let table = self.w.slot(1, 0x11);
        let done = self.w.slot(1, 0x12);
        self.value(selector);
        if selector.class != Class::LONG {
            self.op(0x2c);
            self.raw(0x41);
            self.raw(0);
        }
        self.op_id(0x3b, table);
        if self.tables.resume.is_some() {
            self.mark(arms[0].header);
            self.jump_to(done);
        }
        let mut fallback = None;
        let mut cases = Vec::new();
        for (at, arm) in arms.iter().enumerate() {
            let label = self.w.slot(1, if arm.is_else { 0x14 } else { 0x13 });
            self.define(label);
            self.statements(&arm.body);
            self.mark(arms.get(at + 1).map_or(end, |next| next.header));
            self.jump_to(done);
            if arm.is_else {
                fallback = Some(label);
            } else {
                cases.extend(arm.values.iter().map(|&value| (value, label)));
            }
        }
        sort_cases(&mut cases);
        self.op_id(0x26, table);
        self.op_typed(0x3c, selector.ty);
        self.id(fallback.unwrap_or(done));
        for (value, label) in cases {
            self.constant(value);
            self.op_id(0x3d, label);
        }
        self.op(0x4c);
        self.define(done);
    }
}
