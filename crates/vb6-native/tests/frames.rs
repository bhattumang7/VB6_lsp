//! Parameters, locals, results, error handling frames and their tables.

mod common;

use common::*;
use vb6_native::*;

fn join(parts: &[&[u8]]) -> Vec<u8> {
    parts.concat()
}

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

/// The statement `helper(n)`.
fn done(n: u8) -> [u8; 7] {
    [0x33, 0x41, n, 0x40, 0x41, 0x4c, 0x4b]
}

/// Code of a procedure with a frame whose block is `frame`: everything up to
/// and including the storing of the data block `descriptor`.
fn framed_start(procedure: u8, frame: u8, descriptor: u8) -> Vec<u8> {
    let mut code = PROLOGUE[..16].to_vec();
    code.extend([0x26, procedure, 0, 0x46, 0x4c, 0x53]);
    code.extend([
        0x26, frame, 0, 0x33, 0x41, 0, 0x27, 0x43, 0x26, descriptor, 0,
    ]);
    code.extend([0x32, 0x43, 0x4b]);
    code
}

/// `frame field at offset = 0`.
fn clear_field(frame: u8, offset: u8) -> Vec<u8> {
    vec![
        0x26, frame, 0, 0x33, 0x41, offset, 0x27, 0x41, 0x33, 0x41, 0, 0x32, 0x41, 0x4b,
    ]
}

#[test]
fn parameters_locals_and_a_function_result() {
    let mut module = module(
        Vec::new(),
        vec![
            variable("a", LONG),
            variable("b", INTEGER),
            variable("c", LONG),
            variable("r", LONG),
            variable("h", LONG),
        ],
    );
    module.symbols[0].kind = SymbolKind::Procedure(Signature {
        return_type: Some(LONG),
        calling_convention: 4,
        ..Signature::default()
    });
    let parameter = |symbol, by_value, hidden| Parameter {
        symbol: SymbolId(symbol),
        hidden,
        by_value,
        single_slot: false,
    };
    let procedure = &mut module.procedures[0];
    procedure.parameters = vec![
        parameter(1, false, false),
        parameter(2, true, false),
        parameter(5, true, true),
    ];
    procedure.locals = vec![Local {
        symbol: SymbolId(3),
        zero_fill: true,
    }];
    procedure.exit.result = Some(SymbolId(4));
    let files = build(&module);

    // Declarations: tag, scope, number, attribute, name, kind, 0, storage,
    // linkage, size, flags, type.
    let declaration = |scope, number, name, kind, storage, size| {
        [
            1, scope, number, 0, 0, name, 0, kind, 0, storage, 4, size, 0x00, 0x01, 0,
        ]
    };
    assert_eq!(
        files.symbols.bytes(),
        join(&[
            &[0x0d, 0x01, 0x03, 0x01, 0x12, 0, 0x1f, 0, 1, 1],
            &declaration(1, 0x13, b'a', 3, 3, 4),
            &declaration(1, 0x14, b'b', 1, 3, 2),
            &[0x0d, 0x02],
            &declaration(2, 0x15, b'c', 1, 1, 4),
            &[0x06],
        ])
    );
    // Without optimising the locals are left to the generator.
    assert_eq!(
        files.code.bytes(),
        join(&[
            &PROLOGUE[..16],
            &[0x26, 0x16, 0, 0x46, 0x2d, 0x13, 0, 0x2d, 0x14, 0, 0x4c, 0x53],
            &[0x29, 0x12, 0],
            &[0x26, 0x17, 0, 0x30, 0x41, 0x41, 0x41],
            &[0x54, 0x02, 0x47, 0x54, 0x01, 0x54, 0x00],
        ])
    );
    // Three parameters, hidden ones included; a result of four bytes.
    let globals = files.globals.bytes();
    let record = &globals[globals.len() - 4 - 20..globals.len() - 4];
    assert_eq!(
        &record[..11],
        [0x0e, 0x16, 0, 0, b'p', 0, 1, 5, 4, 0x11, 0x22]
    );
    assert_eq!(&record[17..], [0x24, 0, 3]);
}

#[test]
fn optimised_code_clears_locals_itself() {
    let types = [
        ValueType::new(Class::BYTE, 1),
        INTEGER,
        LONG,
        ValueType::new(Class::DOUBLE, 8),
        ValueType::new(Class::VARIANT, 16),
        ValueType::new(Class::RECORD, 3),
        ValueType::new(Class::LONG, 6),
        ValueType::new(Class::LONG, 9),
    ];
    let symbols = types.iter().map(|&ty| variable("v", ty)).collect();
    let mut module = module(Vec::new(), symbols);
    module.procedures[0].locals = (1..=types.len())
        .map(|symbol| Local {
            symbol: SymbolId(symbol),
            zero_fill: true,
        })
        .collect();
    let flags = Flags {
        optimize: true,
        ..Flags::default()
    };
    let files = write_module(&module, flags, b"m.bas");

    let scalar = |number: u8, ty: &[u8], zero: u8| {
        join(&[&[0x26, number, 0, 0x33], ty, &[zero, 0x32], ty, &[0x4b]])
    };
    let block = |number: u8, size: u8| {
        vec![
            0x33, 0x41, 0x80, 0xad, 0, 0, 0, 0x40, 0x43, // routine
            0x33, 0x41, size, 0x55, 0x42, 0x33, 0x41, 0, 0x55, 0x42, // size, 0
            0x26, number, 0, 0x2c, 0x43, 0, 0x55, 0x42, 0x4c, 0x4b,
        ]
    };
    let variant = [
        0x26, 0x17, 0, 0x33, 0x41, 0, 0x27, 0x41, 0x33, 0x41, 0, 0x32, 0x41, 0x4b,
    ];
    // Variables take 0x13..=0x1a in declaration order, the procedure 0x1b.
    let cleared = join(&[
        &scalar(0x13, &[0x12], 0),
        &scalar(0x14, &[0x21], 0),
        &scalar(0x15, &[0x41], 0),
        &scalar(0x16, &[0x80, 0x81], 0),
        &variant,
        &block(0x18, 3),
        &scalar(0x19, &[0x60], 0),
        &block(0x1a, 9),
    ]);
    let code = files.code.bytes();
    let start = 16 + 6;
    assert_eq!(&code[start..start + cleared.len()], cleared);
    assert_eq!(code.len(), start + cleared.len() + EPILOGUE.len());
}

#[test]
fn a_large_result_is_returned_through_a_pointer() {
    let mut module = module(Vec::new(), vec![variable("r", LONG)]);
    module.procedures[0].result_pointer = Some(SymbolId(1));
    let files = build(&module);
    // The result is numbered first of all.
    assert_eq!(
        files.code.bytes(),
        join(&[
            &PROLOGUE[..16],
            &[0x26, 0x14, 0, 0x26, 0x12, 0, 0x5a, 0xa0, 0x43, 0x99, 0x43, 0x46, 0x4c],
            &[0x2a, 0x12, 0, 0xa0, 0x43, 0, 1, 0x53],
            &[0x29, 0x13, 0, 0x54, 0x02, 0x47],
            &[0x2b, 0x12, 0, 1, 0x54, 0x01, 0x54, 0x00],
        ])
    );
}

#[test]
fn object_method_with_a_result_and_status() {
    let mut module = module(Vec::new(), vec![variable("h", LONG)]);
    module.symbols[0].kind = SymbolKind::Procedure(Signature {
        return_type: Some(LONG),
        object_method: true,
        calling_convention: 4,
        ..Signature::default()
    });
    let procedure = &mut module.procedures[0];
    procedure.returns_status = true;
    procedure.exit.hidden_result = Some(SymbolId(1));
    procedure.exit.result_copy = Some(helper(5));
    let files = build(&module);
    // exit 0x12, hidden 0x13, frame 0x14, procedure 0x15, handler 0x16,
    // frame block 0x17.
    assert_eq!(
        files.code.bytes(),
        join(&[
            &PROLOGUE[..16],
            &[0x26, 0x15, 0, 0x46, 0x2d, 0x13, 0, 0x4c, 0x53],
            &framed_start(0x15, 0x14, 0x17)[22..],
            &clear_field(0x14, 4),
            &[0x4f, 0x25, 0x16, 0],
            &[0x29, 0x12, 0, 0x29, 0x16, 0],
            &done(5),
            // The status kept in the frame is the machine result.
            &[0x26, 0x14, 0, 0x33, 0x41, 4, 0x27, 0x41, 0x30, 0x41, 0x41, 0x41],
            &[0x54, 0x02, 0x47, 0x54, 0x01, 0x54, 0x00],
        ])
    );
    // Frame block: flag word 1 and frame size 8, then the handler.
    assert_eq!(
        files.initializers.bytes(),
        [0, 0x17, 0, 0, 3, 2, 1, 0, 3, 2, 8, 0, 2, 0x16, 0, 0, 4, 7, 9, 0x15, 0,]
    );
}

#[test]
fn resume_next_keeps_statement_addresses() {
    let on_error = stmt(StmtKind::OnError {
        call: helper(1),
        target: None,
        resume_next: true,
        clear: false,
        reset: false,
    });
    let files = build(&module(vec![on_error, stmt(StmtKind::Marker)], Vec::new()));
    // exit 0x12, frame 0x13, procedure 0x14, address table 0x15, frame block
    // 0x16, statements 0x17 (On Error), 0x18 (marker) and 0x19 (exit).
    assert_eq!(
        files.code.bytes(),
        join(&[
            &framed_start(0x14, 0x13, 0x16),
            &clear_field(0x13, 4),
            &clear_field(0x13, 8),
            &[0x29, 0x17, 0],
            &[0x26, 0x13, 0, 0x33, 0x41, 0x10, 0x27, 0x41, 0x33, 0x41, 1, 0x32, 0x41, 0x4b],
            &done(1),
            &[0x29, 0x18, 0],
            &[0x29, 0x19, 0, 0x29, 0x12, 0],
            &[0x54, 0x02, 0x47, 0x54, 0x01, 0x54, 0x00],
        ])
    );
    assert_eq!(
        files.initializers.bytes(),
        [
            // Frame block: the address table only.
            0, 0x16, 0, 0, 3, 2, 0x20, 0, 3, 2, 0x14, 0, //
            3, 4, 0, 0, 0, 0, 3, 4, 0, 0, 0, 0, 3, 4, 0, 0, 0, 0, 3, 4, 0, 0, 0, 0, //
            2, 0x15, 0, 0, 4, 7, // The table: count and the statements' addresses.
            0, 0x15, 0, 0, 3, 4, 3, 0, 0, 0, 2, 0x17, 0, 0, 4, 2, 0x18, 0, 0, 4, 2, 0x19, 0, 0, 4,
            7, 9, 0x14, 0,
        ]
    );
}

#[test]
fn numbered_lines_fill_both_line_tables() {
    let on_error = stmt(StmtKind::OnError {
        call: helper(1),
        target: Some(SymbolId(1)),
        resume_next: false,
        clear: false,
        reset: false,
    });
    let marker = |line| Stmt {
        header: Header {
            line,
            unnumbered: false,
        },
        kind: StmtKind::Expression(None),
    };
    let body = vec![
        on_error,
        marker(0),
        stmt(StmtKind::Label(SymbolId(1))),
        marker(0),
    ];
    let mut module = module(body, vec![label(30, Some(20))]);
    module.procedures[0].exit.line_number_cleanup = Some(helper(2));
    let files = build(&module);
    // exit 0x12, frame 0x13, procedure 0x14, statement lines 0x15, label
    // addresses 0x16, frame block 0x17, label 0x18 (used by On Error).
    let code = files.code.bytes();
    let numbered = |number: u8| {
        vec![
            0x26, 0x13, 0, 0x33, 0x41, 0x10, 0x27, 0x41, 0x33, 0x41, number, 0x32, 0x41, 0x4b,
        ]
    };
    assert_eq!(
        code,
        join(&[
            &framed_start(0x14, 0x13, 0x17),
            &clear_field(0x13, 4),
            &clear_field(0x13, 8),
            &numbered(1),
            &done(1),
            &[0x4f, 0x25, 0x18, 0],
            &numbered(2),
            &[0x29, 0x18, 0],
            &numbered(3),
            &[0x29, 0x12, 0],
            &done(2),
            &[0x54, 0x02, 0x47, 0x54, 0x01, 0x54, 0x00],
        ])
    );
    let initializers = files.initializers.bytes();
    assert_eq!(
        initializers,
        [
            // Frame block: label addresses and statement lines.
            &[0, 0x17, 0, 0, 3, 2, 0x50, 0, 3, 2, 0x14, 0][..],
            &[3, 4, 0, 0, 0, 0, 3, 4, 0, 0, 0, 0, 3, 4, 0, 0, 0, 0],
            &[2, 0x16, 0, 0, 4, 3, 4, 0, 0, 0, 0, 2, 0x15, 0, 0, 4, 7],
            // Label addresses.
            &[0, 0x16, 0, 0, 3, 4, 1, 0, 0, 0, 3, 4, 30, 0, 0, 0, 2, 0x18, 0, 0, 4, 7],
            // Lines of the three numbered statements: none before the label.
            &[0, 0x15, 0, 0, 3, 10, 3, 0, 0, 0, 0, 0, 0, 0, 20, 0, 7],
            &[9, 0x14, 0],
        ]
        .concat()
    );
}

#[test]
fn cleanup_runs_in_nested_regions() {
    let mut module = module(Vec::new(), Vec::new());
    let exit = &mut module.procedures[0].exit;
    exit.cleanup = Some(helper(1));
    exit.release = Some(helper(2));
    exit.error_release = Some(helper(3));
    let files = build(&module);
    // exit 0x12, frame 0x13, procedure 0x14, states 0x15 and 0x16, frame
    // block 0x17, skip label 0x18.
    let code = files.code.bytes();
    assert_eq!(
        code,
        join(&[
            &framed_start(0x14, 0x13, 0x17),
            &[0x8f, 0x53],
            &[0x29, 0x12, 0],
            &[0x54, 0x03, 0x8e, 0x53],
            &[0x29, 0x16, 0],
            &[0x26, 0x13, 0, 0x33, 0x41, 4, 0x27, 0x41, 0x30, 0x41, 0x33, 0x41, 4, 0x0b],
            &[0x38, 0x18, 0],
            &done(3),
            &[0x29, 0x18, 0],
            &done(2),
            &[0x54, 0x03, 0x8e, 0x53],
            &[0x29, 0x15, 0],
            &done(1),
            &[0x54, 0x03, 0x90],
            &[0x54, 0x02, 0x47, 0x54, 0x01, 0x54, 0x00],
        ])
    );
    assert_eq!(
        files.initializers.bytes(),
        [
            0, 0x17, 0, 0, 3, 2, 0x0e, 0, 3, 2, 8, 0, // flags, size
            3, 4, 0, 0, 0, 0, // no status handler
            2, 0x15, 0, 0, 4, 2, 0x16, 0, 0, 4, 7, 9, 0x14, 0,
        ]
    );
}

#[test]
fn class_event_code_tracks_the_instance() {
    let mut module = module(Vec::new(), vec![variable("r", LONG)]);
    let procedure = &mut module.procedures[0];
    procedure.tracks_instance = true;
    procedure.result_pointer = Some(SymbolId(1));
    procedure.frame_flag_80 = true;
    procedure.exit.cleanup = Some(helper(1));
    let files = build(&module);
    // result 0x12, exit 0x13, frame 0x14, procedure 0x15.
    let code = files.code.bytes();
    assert_eq!(
        code,
        join(&[
            &PROLOGUE[..16],
            &[0x26, 0x15, 0, 0x26, 0x12, 0, 0x5a, 0xa0, 0x43, 0x99, 0x43, 0x46, 0x4c],
            &[0x2a, 0x12, 0, 0xa0, 0x43, 0, 1, 0x53],
            // With no status to return, the pointer is not copied on entry.
            &framed_start(0x15, 0x14, 0x17)[22..],
            &[0x26, 0x12, 0, 0x33, 0x41, 0x80, 0xfe, 0xff, 0xff, 0xff, 0x17, 0x43, 0x4b],
            &[0x8f, 0x53],
            &[0x29, 0x13, 0],
            &clear_field(0x14, 4),
            &[0x54, 0x03, 0x8e, 0x53, 0x54, 0x03, 0x8e, 0x53],
            &[0x29, 0x16, 0],
            &done(1),
            &[0x54, 0x03, 0x90, 0x54, 0x02, 0x47],
            &[0x2b, 0x12, 0, 1, 0x54, 0x01, 0x54, 0x00],
        ])
    );
    assert_eq!(files.initializers.bytes()[4..8], [3, 2, 0x82, 0]);
}

#[test]
fn resume_to_a_label_needs_no_frame() {
    let resume = stmt(StmtKind::Resume {
        call: helper(1),
        target: Some(SymbolId(1)),
        next: false,
    });
    let module = module(vec![resume], vec![label(0, None)]);
    assert_eq!(body_code(&module), join(&[&done(1), &[0x3a, 0x14, 0]]));
    assert_eq!(build(&module).initializers.bytes(), [9, 0x13, 0]);
}

#[test]
fn error_clearing_widens_an_existing_frame() {
    let clear = stmt(StmtKind::OnError {
        call: helper(1),
        target: None,
        resume_next: false,
        clear: true,
        reset: false,
    });
    let mut module = module(vec![clear], Vec::new());
    module.procedures[0].exit.cleanup = Some(helper(2));
    let files = build(&module);
    // exit 0x12, frame 0x13, procedure 0x14, state 0x15, frame block 0x16.
    let code = files.code.bytes();
    let start = [
        &framed_start(0x14, 0x13, 0x16)[..],
        &clear_field(0x13, 4),
        &[0x8f, 0x53],
        // No handler address is set up for this form.
        &done(1),
        &[0x29, 0x12, 0],
    ]
    .concat();
    assert_eq!(&code[..start.len()], start);
    // Frame size 8 instead of 4.
    assert_eq!(
        files.initializers.bytes(),
        [
            0, 0x16, 0, 0, 3, 2, 2, 0, 3, 2, 8, 0, 3, 4, 0, 0, 0, 0, 2, 0x15, 0, 0, 4, 7, 9, 0x14,
            0,
        ]
    );
}

#[test]
fn handler_forms_set_their_address() {
    let on_error = |target, reset| {
        stmt(StmtKind::OnError {
            call: helper(1),
            target,
            resume_next: false,
            clear: false,
            reset,
        })
    };
    // Without a status handler or label the address is 0.
    for reset in [false, true] {
        let files = build(&module(vec![on_error(None, reset)], Vec::new()));
        let code = files.code.bytes();
        let set = [&done(1)[..], &[0x4f, 0x25, 0, 0, 0x29, 0x12]].concat();
        let at = code.len() - EPILOGUE.len() - set.len() + 2;
        assert_eq!(&code[at..at + set.len()], set);
    }
}

#[test]
fn multithreaded_code_computes_the_static_base() {
    let thread_data = |symbol| {
        expr(
            LONG,
            ExprKind::Variable {
                symbol: SymbolId(symbol),
                thread_relative: true,
            },
        )
    };
    let body = vec![stmt(StmtKind::Call(thread_data(1)))];
    let mut module = module(body, vec![variable("s", LONG)]);
    module.procedures[0].exit.static_base = Some(helper(7));
    let flags = Flags {
        multithreaded: true,
        ..Flags::default()
    };
    let files = write_module(&module, flags, b"m.bas");
    // base 0x14, variable 0x15.
    let code = files.code.bytes();
    assert_eq!(
        code[22..code.len() - EPILOGUE.len()],
        [
            0x26, 0x14, 0, 0x33, 0x41, 7, 0x40, 0x41, 0x4c, 0x32, 0x41, 0x4b, // base
            0x26, 0x15, 0, 0x26, 0x14, 0, 0x30, 0x41, 0x02, 0x30, 0x41, 0x4b,
        ]
    );
    // Single threaded, the flag on the access is ignored.
    assert_eq!(body_code(&module), [0x26, 0x14, 0, 0x30, 0x41, 0x4b]);
}

#[test]
fn overflow_check_after_the_body() {
    let mut module = module(Vec::new(), Vec::new());
    module.procedures[0].exit.overflow_check = Some(helper(6));
    let files = build(&module);
    // exit 0x12, flag 0x13, procedure 0x14.
    assert_eq!(
        files.code.bytes(),
        join(&[
            &PROLOGUE[..15],
            &[0x4f, 0x25, 0x13, 0, 0x53, 0x26, 0x14, 0, 0x46, 0x4c, 0x53],
            &[0x29, 0x12, 0, 0x54, 0x02, 0x47, 0x29, 0x13, 0],
            &done(6),
            &[0x54, 0x01, 0x54, 0x00],
        ])
    );
}
