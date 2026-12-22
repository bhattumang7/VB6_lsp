mod common;

use common::*;
use vb6_native::*;

const GLOBALS_HEAD: &[u8] = &[0x11, 0x86, 0x03, 0x96, 0xba, 0x30, 0x01];
const GLOBALS_NAMES: &[u8] = &[
    0x05, 0x02, 0x06, 0x00, 0x00, 0x00, 0x00, 0x00, // header tail
    0x12, 0x10, 0x00, b'm', b'.', b'b', b'a', b's', 0x00, // source
    0x09, 0x11, 0x00, b'.', b't', b'e', b'x', b't', b'$', b'1', 0x00, 0x00, 0x00,
];
const GLOBALS_END: &[u8] = &[0x0a, 0x00, 0x00, 0x00];

fn globals(count: u32, middle: &[u8]) -> Vec<u8> {
    [
        GLOBALS_HEAD,
        &count.to_le_bytes(),
        GLOBALS_NAMES,
        middle,
        GLOBALS_END,
    ]
    .concat()
}

#[test]
fn module_without_procedures() {
    let files = build(&Module::default());
    assert_eq!(files.globals.bytes(), globals(0x12, &[]));
    assert_eq!(files.symbols.bytes(), [0u8; 0]);
    assert_eq!(files.code.bytes(), [0u8; 0]);
    assert_eq!(files.initializers.bytes(), [0u8; 0]);
    assert_eq!(files.debug.bytes(), [0u8; 0]);
}

#[test]
fn debug_file_of_an_empty_module() {
    let flags = Flags {
        debug_info: true,
        ..Flags::default()
    };
    let files = write_module(&Module::default(), flags, b"m.bas");
    assert_eq!(
        files.debug.bytes(),
        [0x0c, 0x01, 0x0a, 0x00, 0x03, 0x04, 0x02, 0x00, 0x00, 0x00, 0x07]
    );
}

#[test]
fn empty_procedure_in_every_file() {
    let files = build(&module(Vec::new(), Vec::new()));
    let record = [
        0x0e, 0x13, 0x00, 0x00, b'p', 0x00, // procedure
        0x07, 0x05, 0x00, // no result, defined, no size
        0x11, 0x02, // flags
        0x11, 0x00, 0x00, // section
        0x00, 0x00, // code and symbol offsets
        0x0b, // instructions
        0x24, 0x00, 0x00, // no parameters
    ];
    assert_eq!(files.globals.bytes(), globals(0x14, &record));
    assert_eq!(
        files.symbols.bytes(),
        [
            0x0d, 0x01, // scope
            0x03, 0x01, 0x12, 0x00, 0x1f, 0x00, 0x01, 0x01, // exit label
            0x0d, 0x02, // scope
            0x06,
        ]
    );
    assert_eq!(files.code.bytes(), [PROLOGUE, EPILOGUE].concat());
    assert_eq!(files.initializers.bytes(), [0x09, 0x13, 0x00]);
    assert_eq!(files.debug.bytes(), [0u8; 0]);
}

#[test]
fn second_procedure_records_where_its_parts_start() {
    let mut module = module(Vec::new(), vec![sub("q")]);
    let mut second = module.procedures[0].clone();
    second.symbol = SymbolId(1);
    second.line = 200;
    second.exit.header.line = 200;
    module.line_offset = 3;
    module.procedures.push(second);
    let files = build(&module);

    let code = files.code.bytes();
    let first_code = PROLOGUE.len() + EPILOGUE.len();
    // Line 204 takes the long form.
    let line: &[u8] = &[0x4f, 0x01, 0x80, 0xcc, 0x00];
    assert_eq!(&code[first_code + 11..first_code + 16], line);

    let record = |number: u8, name: u8, code_at: u8, symbols_at: u8| {
        vec![
            0x0e, number, 0x00, 0x00, name, 0x00, 0x07, 0x05, 0x00, 0x11, 0x02, 0x11, 0x00, 0x00,
            code_at, symbols_at, 0x0b, 0x24, 0x00, 0x00,
        ]
    };
    let records = [
        record(0x13, b'p', 0, 0),
        record(0x15, b'q', first_code as u8, 13),
    ]
    .concat();
    assert_eq!(files.globals.bytes(), globals(0x16, &records));
    assert_eq!(
        files.initializers.bytes(),
        [0x09, 0x13, 0x00, 0x09, 0x15, 0x00]
    );
}

#[test]
fn references_are_declared_newest_first() {
    let shared = |text: &str, decorated: bool| Symbol {
        name: SymbolName {
            text: text.as_bytes().to_vec(),
            decorated,
        },
        declare_in_globals: true,
        kind: SymbolKind::Variable(Variable {
            ty: LONG,
            shared: true,
            ..Variable::default()
        }),
    };
    let external = Symbol {
        name: SymbolName {
            text: b"_f".to_vec(),
            decorated: true,
        },
        declare_in_globals: true,
        kind: SymbolKind::Procedure(Signature {
            return_type: Some(LONG),
            calling_convention: 1,
            forward_declared: true,
            ..Signature::default()
        }),
    };
    let body = vec![
        stmt(StmtKind::Call(read(1, LONG))),
        stmt(StmtKind::Call(expr(
            LONG,
            ExprKind::Constant(ExternalId(0)),
        ))),
        stmt(StmtKind::Call(expr(
            LONG,
            ExprKind::Call(Box::new(Call {
                target: CallTarget::Direct(SymbolId(2)),
                arguments: Vec::new(),
                through_helper: false,
            })),
        ))),
    ];
    let mut module = module(body, vec![shared("_v", true), external]);
    module.externals.push(ExternalName {
        decorated: b"_str".to_vec(),
        module_type: None,
    });
    let files = build(&module);

    let function = [
        0x04, 0x16, 0x00, 0x00, b'f', 0x00, 0x01, 0x04, 0x04, // record
        0x01, 0xa0, 0x02, 0x00, // flags 0x12001
        0x00,
    ];
    let constant = [
        0x01, 0x00, 0x15, 0x00, 0x00, b's', b't', b'r', 0x00, 0x06, 0x00, 0x02, 0x02, 0x01, 0x00,
        0x21, 0x00,
    ];
    let data = [
        0x01, 0x00, 0x14, 0x00, 0x24, b'v', 0x00, 0x01, 0x00, 0x02, 0x02, 0x04, 0x00, 0x01, 0x00,
    ];
    let procedure = [
        0x0e, 0x13, 0x00, 0x00, b'p', 0x00, 0x07, 0x05, 0x00, 0x11, 0x02, 0x11, 0x00, 0x00, 0x00,
        0x00, 0x14, 0x24, 0x00, 0x00,
    ];
    assert_eq!(
        files.globals.bytes(),
        globals(
            0x17,
            &[&procedure[..], &function, &constant, &data].concat()
        )
    );
}

#[test]
fn flags_are_unpacked_from_the_job_word() {
    assert_eq!(Flags::from_word(0), Flags::default());
    assert_eq!(
        Flags::from_word(0x7ff),
        Flags {
            debug_info: true,
            optimize: true,
            no_aliasing: true,
            fast_code: true,
            remove_overflow_checks: true,
            remove_float_checks: true,
            multithreaded: true,
            unrounded_float: true,
        }
    );
}

#[test]
fn the_option_word_of_a_procedure() {
    let word = |flags: Flags, body: Vec<Stmt>| {
        let files = write_module(&module(body, vec![label(0, None)]), flags, b"m.bas");
        files.code.bytes()[..7].to_vec()
    };
    let head = |value: u32| {
        let mut bytes = vec![0x4f, 0x1f, 0x80];
        bytes.extend(value.to_le_bytes());
        bytes
    };
    let optimized = Flags {
        optimize: true,
        ..Flags::default()
    };
    assert_eq!(word(optimized, Vec::new()), head(0x0024_0e00));
    let jump = vec![stmt(StmtKind::GoToUnless {
        condition: int(0),
        target: SymbolId(1),
    })];
    assert_eq!(word(optimized, jump), head(0x8004_0c00));
    let handler = vec![stmt(StmtKind::OnError {
        call: int(0),
        target: Some(SymbolId(1)),
        resume_next: false,
        clear: false,
        reset: false,
    })];
    assert_eq!(word(optimized, handler), head(0x0024_0c00));
    let everything = Flags {
        fast_code: true,
        no_aliasing: true,
        remove_float_checks: true,
        unrounded_float: true,
        ..Flags::default()
    };
    assert_eq!(word(everything, Vec::new()), head(0x8280_0000));
}
