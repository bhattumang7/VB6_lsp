//! One procedure: its frame, prologue, epilogue and the data tables kept for
//! error handling.

use crate::declarations::{Declaration, Target};
use crate::statement::Loops;
use crate::tree::{Class, Procedure, Stmt, StmtKind, SymbolId, SymbolKind, ValueType};
use crate::writer::Writer;

const LONG: ValueType = ValueType::new(Class::LONG, 4);
const GENERIC_LONG: Class = Class(0x17);

/// What the statements of a procedure require of its frame.
#[derive(Clone, Copy, Debug, Default)]
struct Analysis {
    /// `On Error` naming a handler.
    handler: bool,
    resume_next: bool,
    resume: bool,
    clears: bool,
    conditional_jump: bool,
    /// Some label supplies a line number to the statements after it.
    numbered_label: bool,
    /// Labels recorded with their addresses.
    address_labels: u32,
}

impl Analysis {
    fn of(body: &[Stmt], writer: &Writer<'_>) -> Self {
        let mut analysis = Analysis::default();
        analysis.scan(body, writer);
        analysis
    }

    fn scan(&mut self, body: &[Stmt], writer: &Writer<'_>) {
        for statement in body {
            match &statement.kind {
                StmtKind::Label(symbol) => {
                    let SymbolKind::Label(label) = writer.module.symbols[symbol.0].kind else {
                        panic!("symbol {} is placed as a label but is not one", symbol.0);
                    };
                    self.numbered_label |= label.statement_number.is_some();
                    self.address_labels += u32::from(label.address_number != 0);
                }
                StmtKind::GoToUnless { .. } => self.conditional_jump = true,
                StmtKind::OnError {
                    target,
                    resume_next,
                    clear,
                    reset,
                    ..
                } => {
                    if target.is_some() || *reset {
                        self.handler = true;
                    } else if *resume_next {
                        self.handler = true;
                        self.resume_next = true;
                    } else if *clear {
                        self.clears = true;
                    }
                }
                StmtKind::Resume { target, next, .. } => {
                    self.clears = true;
                    if target.is_none() {
                        if *next {
                            self.resume_next = true;
                        } else {
                            self.resume = true;
                        }
                    }
                }
                StmtKind::If { body, arms, .. } => {
                    self.scan(body, writer);
                    for arm in arms {
                        self.scan(&arm.body, writer);
                    }
                }
                StmtKind::Switch { arms, .. } => {
                    for arm in arms {
                        self.scan(&arm.body, writer);
                    }
                }
                StmtKind::For { body, .. }
                | StmtKind::RuntimeFor { body, .. }
                | StmtKind::While { body, .. }
                | StmtKind::Do { body, .. }
                | StmtKind::LoopWhile { body, .. } => self.scan(body, writer),
                _ => {}
            }
        }
    }
}

/// The data blocks a frame record points to, by their numbers.
#[derive(Clone, Copy, Debug, Default)]
pub(crate) struct Tables {
    /// Code address of every statement, for `Resume`.
    pub(crate) resume: Option<u32>,
    /// Line number and address of numbered lines.
    line_addresses: Option<u32>,
    /// Line number of every statement, for `Resume Next` handlers.
    pub(crate) line_words: Option<u32>,
}

/// What the debug tables need to know, in source order.
#[derive(Clone, Copy, Debug)]
pub(crate) enum Event {
    Label(SymbolId),
    Statement { label: Option<u32> },
}

/// The state while one procedure is written.
pub(crate) struct Body<'w, 'm> {
    pub(crate) w: &'w mut Writer<'m>,
    /// Instruction bytes written.
    pub(crate) instructions: u32,
    pub(crate) current_line: Option<u16>,
    pub(crate) tables: Tables,
    pub(crate) events: Vec<Event>,
    pub(crate) statements: u16,
    pub(crate) loops: Loops,
    pub(crate) exit_label: u32,
    /// Label of the handler that turns errors into a status code.
    pub(crate) status_handler: Option<u32>,
    pub(crate) static_base: Option<u32>,
    frame: u32,
    /// Slots of the three cleanup states.
    cleanup: Option<u32>,
    release: Option<u32>,
}

impl<'w, 'm> Body<'w, 'm> {
    fn new(w: &'w mut Writer<'m>) -> Self {
        Body {
            w,
            instructions: 0,
            current_line: None,
            tables: Tables::default(),
            events: Vec::new(),
            statements: 0,
            loops: Loops::new(),
            exit_label: 0,
            status_handler: None,
            static_base: None,
            frame: 0,
            cleanup: None,
            release: None,
        }
    }

    fn enter_scope(&mut self) {
        self.w.depth += 1;
        self.op(0x53);
        if self.w.depth != 3 {
            let depth = self.w.depth;
            self.w.out.symbols.byte(0x0d);
            self.w.out.symbols.byte(depth.min(3));
        }
    }

    fn exit_scope(&mut self) {
        self.w.depth -= 1;
        self.op(0x54);
        let depth = self.w.depth;
        self.raw(depth);
    }

    /// A field of the frame block, by its offset in the machine frame.
    pub(crate) fn frame_field(&mut self, offset: i32, class: Class, load: bool) {
        self.op_id(0x26, self.frame);
        self.constant(offset - 0xc);
        let ty = ValueType::new(class, 4);
        self.op_typed(0x27, ty);
        if load {
            self.op_typed(0x30, ty);
        }
    }

    fn store_long_field(&mut self, offset: i32, value: i32) {
        self.frame_field(offset, Class::LONG, false);
        self.constant(value);
        self.op_typed(0x32, LONG);
        self.op(0x4b);
    }

    fn set_up_frame(
        &mut self,
        procedure: &Procedure,
        analysis: Analysis,
        status: bool,
        frame_size: u32,
        result: u32,
    ) {
        let exit = &procedure.exit;
        if analysis.numbered_label && analysis.handler {
            self.tables.line_words = Some(self.w.allocate());
        }
        if analysis.resume_next || analysis.resume {
            self.tables.resume = Some(self.w.allocate());
        }
        if analysis.address_labels != 0 {
            self.tables.line_addresses = Some(self.w.allocate());
        }
        if exit.cleanup.is_some() {
            self.cleanup = Some(self.w.slot(4, 0x24));
        }
        if exit.error_release.is_some() || exit.release.is_some() {
            self.release = Some(self.w.slot(4, 0x24));
        }
        if status {
            self.status_handler = Some(self.w.slot(4, 0x24));
        }
        let descriptor = self.w.allocate();

        let mut present = 0u16;
        let mut record_size = 4;
        let items = [
            (status, 1, 8),
            (exit.cleanup.is_some(), 2, 0xc),
            (exit.release.is_some(), 4, 0x10),
            (exit.error_release.is_some(), 8, 0x10),
            (self.tables.line_addresses.is_some(), 0x10, 0x14),
            (self.tables.resume.is_some(), 0x20, 0x18),
            (self.tables.line_words.is_some(), 0x40, 0x1c),
        ];
        for (has, bit, size) in items {
            if has {
                present |= bit;
                record_size = size;
            }
        }
        if procedure.frame_flag_80 {
            present |= 0x80;
        }

        self.w.data_block(descriptor, record_size);
        for value in [present, frame_size as u16] {
            let data = &mut self.w.out.initializers;
            data.byte(3);
            data.compact(2);
            data.word(value);
        }
        // Each entry is written while its own or a later one is present.
        let entries = [
            (0x7f, self.status_handler),
            (0x7e, self.cleanup),
            (0x7c, self.release),
            (0x70, self.tables.line_addresses),
            (0x60, self.tables.resume),
            (0x40, self.tables.line_words),
        ];
        for (mask, number) in entries {
            if (present & mask) != 0 {
                match number {
                    Some(number) => self.w.address_item(number),
                    None => self.w.dword_item(0),
                }
            }
        }
        self.w.out.initializers.byte(7);

        self.frame_field(0x0c, GENERIC_LONG, false);
        self.op_id(0x26, descriptor);
        self.op_typed(0x32, ValueType::new(GENERIC_LONG, 4));
        self.op(0x4b);

        let tracks = procedure.tracks_instance;
        if analysis.handler || analysis.clears || status {
            self.frame_field(0x10, Class::LONG, false);
            if tracks {
                self.op_id(0x26, result);
                self.op_typed(0x30, ValueType::new(Class(0x16), 4));
                self.constant(1);
                self.op(0x0b);
            } else {
                self.constant(0);
            }
            self.op_typed(0x32, LONG);
            self.op(0x4b);
        }
        if tracks {
            self.op_id(0x26, result);
            self.constant(-2);
            self.op_typed(0x17, ValueType::new(Class(0x16), 4));
            self.op(0x4b);
        }
        if analysis.handler || analysis.resume || analysis.resume_next {
            self.store_long_field(0x14, 0);
        }
        if self.protected(procedure) {
            self.op(0x8f);
            self.enter_scope();
        }
        if let Some(handler) = self.status_handler {
            self.raw(0x4f);
            self.raw(0x25);
            self.id(handler);
        }
    }

    fn protected(&self, procedure: &Procedure) -> bool {
        let exit = &procedure.exit;
        exit.cleanup.is_some() || exit.release.is_some() || exit.error_release.is_some()
    }

    /// Writes the procedure's result through the hidden result parameter.
    fn copy_result(&mut self, result: SymbolId, on_entry: bool) {
        self.constant(if on_entry { 4 } else { 8 });
        let number = self.w.symbol_number(result);
        self.op_id(0x26, number);
        for code in [0x30, 0x30, 0x30, 0x9a] {
            self.op(code);
            self.short(0x43);
        }
        self.op(0x3e);
        self.raw(7);
        self.raw(0x10);
        self.op(0x4c);
        self.op(0x4b);
    }

    /// Clears a local that the generator's own zeroing does not cover.
    fn zero_fill(&mut self, local: SymbolId) {
        let SymbolKind::Variable(variable) = &self.w.module.symbols[local.0].kind else {
            panic!("symbol {} is cleared but is not a variable", local.0);
        };
        let mut ty = variable.ty;
        let variant = ty.class == Class::VARIANT;
        if variant {
            ty.size = 4;
        }
        let block = matches!(ty.class, Class::FIXED_STRING | Class::RECORD);
        if block || ty.size > 8 {
            self.constant(0xad);
            self.op(0x40);
            self.raw(0x43);
            for value in [ty.size as i32, 0] {
                self.constant(value);
                self.op(0x55);
                self.raw(0x42);
            }
            let number = self.w.symbol_number(local);
            self.op_id(0x26, number);
            self.op(0x2c);
            self.short(0x43);
            self.raw(0);
            self.op(0x55);
            self.raw(0x42);
            self.op(0x4c);
        } else {
            let class = match ty.size {
                1 => Class(5),
                2 => Class(6),
                4 => Class(8),
                8 => Class(0x0d),
                _ => Class(0),
            };
            let as_scalar = ValueType::new(class, ty.size);
            let number = self.w.symbol_number(local);
            self.op_id(0x26, number);
            if variant {
                self.constant(0);
                self.op_typed(0x27, as_scalar);
            }
            self.op_typed(0x33, as_scalar);
            if class == Class(0x0d) {
                self.w.out.code.signed(0);
            } else {
                self.w.out.code.wide(0);
            }
            self.op_typed(0x32, as_scalar);
        }
        self.op(0x4b);
    }

    fn epilogue(
        &mut self,
        procedure: &Procedure,
        analysis: Analysis,
        status: bool,
        copy_out: bool,
        tracks: bool,
    ) {
        let exit = &procedure.exit;
        let SymbolKind::Procedure(signature) = &self.w.module.symbols[procedure.symbol.0].kind
        else {
            panic!("the procedure's symbol is not a procedure");
        };
        let has_value = signature.return_type.is_some();

        self.line(exit.header.line);
        self.track(exit.header, false, None);
        self.op_id(0x29, self.exit_label);
        if analysis.address_labels != 0 {
            let call = exit
                .line_number_cleanup
                .as_ref()
                .expect("numbered lines need their cleanup call");
            self.statement(call);
        } else if tracks {
            self.store_long_field(0x10, 0);
        }
        if let Some(handler) = self.status_handler {
            self.op_id(0x29, handler);
        }
        if self.protected(procedure) {
            self.protected_exit(procedure);
        }

        if !signature.object_method {
            if let Some(ty) = signature.return_type {
                let value = exit.result.expect("a function has a result variable");
                let number = self.w.symbol_number(value);
                self.op_id(0x26, number);
                self.op_typed(0x30, ty);
                self.op_typed(0x41, ty);
            }
        } else {
            if copy_out {
                let result = procedure.result_pointer.expect("set when copying out");
                self.copy_result(result, false);
            }
            if has_value {
                let copy = exit
                    .result_copy
                    .as_ref()
                    .expect("a method with a result copies it out");
                self.statement(copy);
            }
            if status {
                self.frame_field(0x10, Class::LONG, true);
            } else {
                self.constant(0);
            }
            self.op(0x41);
            self.raw(0x41);
        }
        self.exit_scope();
        if self.w.flags.debug_info {
            self.raw(0x4f);
            self.raw(0x12);
        }
        self.op(0x47);
    }

    /// The nested regions in which cleanup runs even when it fails.
    fn protected_exit(&mut self, procedure: &Procedure) {
        let exit = &procedure.exit;
        self.exit_scope();
        self.op(0x8e);
        self.enter_scope();
        if let Some(state) = self.release {
            self.op_id(0x29, state);
        }
        if let Some(release) = &exit.error_release {
            let mut skip = None;
            if exit.release.is_some() {
                let label = self.w.slot(1, 0x24);
                self.frame_field(0x10, Class::LONG, true);
                self.constant(4);
                self.op(0x0b);
                self.op_id(0x38, label);
                skip = Some(label);
            }
            self.statement(release);
            if let Some(label) = skip {
                self.op_id(0x29, label);
            }
        }
        if let Some(release) = &exit.release {
            self.statement(release);
        }
        self.exit_scope();
        self.op(0x8e);
        self.enter_scope();
        if let (Some(cleanup), Some(state)) = (&exit.cleanup, self.cleanup) {
            self.op_id(0x29, state);
            self.statement(cleanup);
        }
        self.exit_scope();
        self.op(0x90);
    }

    /// The tables of statement addresses and line numbers.
    fn debug_tables(&mut self, address_labels: u32) {
        let count = u32::from(self.statements);
        if let Some(number) = self.tables.resume {
            self.w.data_block(number, count * 4 + 8);
            self.w.dword_item(count);
            for event in &self.events {
                if let Event::Statement {
                    label: Some(label), ..
                } = event
                {
                    self.w.address_item(*label);
                }
            }
            self.w.out.initializers.byte(7);
        }
        if let Some(number) = self.tables.line_addresses {
            self.w.data_block(number, address_labels * 8 + 4);
            self.w.dword_item(address_labels);
            for event in &self.events {
                if let Event::Label(symbol) = *event {
                    let SymbolKind::Label(label) = self.w.module.symbols[symbol.0].kind else {
                        continue;
                    };
                    if label.address_number != 0 {
                        self.w.dword_item(u32::from(label.address_number));
                        let target = self.w.symbol_number(symbol);
                        self.w.address_item(target);
                    }
                }
            }
            self.w.out.initializers.byte(7);
        }
        if let Some(number) = self.tables.line_words {
            let size = count * 2 + 4;
            self.w.data_block(number, size);
            let data = &mut self.w.out.initializers;
            data.byte(3);
            data.compact(size as i32);
            data.dword(count);
            let mut current = 0;
            for event in &self.events {
                match *event {
                    Event::Label(symbol) => {
                        if let SymbolKind::Label(label) = self.w.module.symbols[symbol.0].kind {
                            current = label.statement_number.unwrap_or(current);
                        }
                    }
                    Event::Statement { .. } => data.word(current),
                }
            }
            data.byte(7);
        }
    }
}

impl Writer<'_> {
    pub(crate) fn procedure(&mut self, procedure: &Procedure, source: u32, section: u32) {
        let module = self.module;
        let SymbolKind::Procedure(signature) = &module.symbols[procedure.symbol.0].kind else {
            panic!("the procedure's symbol is not a procedure");
        };
        let exit = &procedure.exit;
        let flags = self.flags;
        let analysis = Analysis::of(&procedure.body, self);

        let status = signature.object_method && procedure.returns_status;
        let hidden = signature.object_method && signature.return_type.is_some();
        let result = procedure
            .result_pointer
            .map(|symbol| (symbol, self.symbol_number(symbol)));
        let copy_out = result.is_some() && procedure.returns_status;
        let overflow_check = exit
            .overflow_check
            .as_ref()
            .filter(|_| !flags.remove_overflow_checks);
        let needs_frame = analysis.handler
            || status
            || analysis.resume_next
            || analysis.resume
            || exit.cleanup.is_some()
            || exit.release.is_some()
            || exit.error_release.is_some();

        let symbols_start = self.out.symbols.position();
        let code_start = self.out.code.position();
        let code_flags = flags.procedure_word(
            analysis.resume_next || analysis.resume,
            analysis.conditional_jump,
            analysis.handler,
        );
        let zero_fill = (code_flags & 0x20_0000) != 0;
        self.depth = 0;

        let mut body = Body::new(self);
        body.raw(0x4f);
        body.raw(0x1f);
        body.w.out.code.signed(code_flags as i32);
        body.raw(0x4f);
        body.raw(2);
        body.id(source);
        body.line(procedure.line);
        body.enter_scope();
        body.exit_label = body.w.slot(1, 0x1f);
        let overflow_flag = overflow_check.map(|_| {
            let number = body.w.slot(1, 0x24);
            body.raw(0x4f);
            body.raw(0x25);
            body.id(number);
            number
        });

        let address = |scope| Declaration {
            scope,
            parameter: true,
            by_address: false,
            external: false,
        };
        let hidden_result = hidden.then(|| {
            let symbol = exit
                .hidden_result
                .expect("a method with a result has a hidden parameter");
            let number = body.w.symbol_number(symbol);
            body.w.variable(Target::Symbols, symbol, address(1));
            number
        });
        let visible = || procedure.parameters.iter().filter(|p| !p.hidden);
        for parameter in visible() {
            let how = Declaration {
                by_address: !parameter.by_value,
                ..address(1)
            };
            body.w.variable(Target::Symbols, parameter.symbol, how);
        }
        if let Some((symbol, _)) = result {
            body.w.variable(Target::Symbols, symbol, address(1));
        }
        body.enter_scope();
        for local in &procedure.locals {
            let how = Declaration {
                scope: 2,
                parameter: false,
                by_address: false,
                external: false,
            };
            body.w.variable(Target::Symbols, local.symbol, how);
        }

        let mut frame_size = 0;
        if needs_frame {
            let size = if analysis.resume_next
                || analysis.resume
                || (analysis.handler && analysis.numbered_label)
            {
                0x20
            } else if analysis.address_labels != 0 {
                0x1c
            } else if analysis.handler {
                0x18
            } else if analysis.clears
                || status
                || (exit.error_release.is_some() && exit.release.is_some())
            {
                0x14
            } else {
                0x10
            };
            frame_size = size - 0xc;
            body.frame = body
                .w
                .temporary(ValueType::new(Class::RECORD, frame_size), 0x10_0000);
        }

        let number = body.w.symbol_number(procedure.symbol);
        body.op_id(0x26, number);
        if let Some((_, result)) = result {
            body.op_id(0x26, result);
            body.op(0x5a);
            body.short(0x2043);
            body.op(0x99);
            body.short(0x43);
        }
        body.op(0x46);
        if let Some(number) = hidden_result {
            body.op_id(0x2d, number);
        }
        for parameter in visible() {
            let number = body.w.symbol_number(parameter.symbol);
            body.op_id(0x2d, number);
        }
        body.op(0x4c);
        if let Some((_, result)) = result {
            body.op_id(0x2a, result);
            body.short(0x2043);
            body.raw(0);
            body.raw(1);
        }
        if flags.debug_info {
            body.raw(0x4f);
            body.raw(0x11);
        }
        body.enter_scope();

        if needs_frame {
            let result_number = result.map(|(_, number)| number);
            let result_number = if procedure.tracks_instance {
                result_number.expect("instance tracking needs the result pointer")
            } else {
                0
            };
            body.set_up_frame(procedure, analysis, status, frame_size, result_number);
        }
        if let (true, Some((symbol, _))) = (copy_out, result) {
            body.copy_result(symbol, true);
        }
        if zero_fill {
            for local in procedure.locals.iter().filter(|local| local.zero_fill) {
                body.zero_fill(local.symbol);
            }
        }
        if let (true, Some(base)) = (flags.multithreaded, &exit.static_base) {
            let number = body.w.temporary(LONG, 0);
            body.static_base = Some(number);
            body.op_id(0x26, number);
            body.value(base);
            body.op_typed(0x32, LONG);
            body.op(0x4b);
        }
        body.statements(&procedure.body);
        let tracks = needs_frame && procedure.tracks_instance;
        body.epilogue(procedure, analysis, status, copy_out, tracks);
        if let Some((_, result)) = result {
            body.op_id(0x2b, result);
            body.raw(1);
        }
        if let (Some(flag), Some(check)) = (overflow_flag, overflow_check) {
            body.op_id(0x29, flag);
            body.statement(check);
        }
        body.exit_scope();
        body.exit_scope();
        body.debug_tables(analysis.address_labels);
        let instructions = body.instructions;

        self.out.symbols.byte(6);
        let form = if needs_frame { 0x1200 } else { 0x200 };
        self.defined_procedure(procedure.symbol, form, section);
        let parameters = procedure.parameters.len() + usize::from(hidden);
        let globals = &mut self.out.globals;
        globals.signed(code_start as i32);
        globals.signed(symbols_start as i32);
        globals.compact(instructions.min(0xffff) as i32);
        globals.word(0x24);
        globals.byte(parameters as u8);
        let number = self.symbol_number(procedure.symbol);
        self.out.initializers.byte(9);
        self.out.initializers.id(number);
        if let Some((symbol, _)) = result {
            self.forget_symbol(symbol);
        }
    }
}
