//! Builders for small modules and the fixed code around a procedure body.

#![allow(dead_code)]

use vb6_native::*;

pub const LONG: ValueType = ValueType::new(Class::LONG, 4);
pub const INTEGER: ValueType = ValueType::new(Class::INTEGER, 2);
pub const BOOLEAN: ValueType = ValueType::new(Class::BOOLEAN, 2);

pub fn name(text: &str) -> SymbolName {
    SymbolName {
        text: text.as_bytes().to_vec(),
        decorated: false,
    }
}

pub fn sub(text: &str) -> Symbol {
    Symbol {
        name: name(text),
        declare_in_globals: false,
        kind: SymbolKind::Procedure(Signature {
            calling_convention: 4,
            ..Signature::default()
        }),
    }
}

pub fn variable(text: &str, ty: ValueType) -> Symbol {
    Symbol {
        name: name(text),
        declare_in_globals: false,
        kind: SymbolKind::Variable(Variable {
            ty,
            procedure_scoped: true,
            ..Variable::default()
        }),
    }
}

pub fn label(address_number: u16, statement_number: Option<u16>) -> Symbol {
    Symbol {
        name: name("l"),
        declare_in_globals: false,
        kind: SymbolKind::Label(Label {
            address_number,
            statement_number,
        }),
    }
}

/// A module with one `Sub`, symbol 0; further symbols follow from 1.
pub fn module(body: Vec<Stmt>, symbols: Vec<Symbol>) -> Module {
    let mut all = vec![sub("p")];
    all.extend(symbols);
    Module {
        symbols: all,
        procedures: vec![Procedure {
            symbol: SymbolId(0),
            line: 0,
            parameters: Vec::new(),
            locals: Vec::new(),
            result_pointer: None,
            returns_status: false,
            frame_flag_80: false,
            tracks_instance: false,
            body,
            exit: Exit::default(),
        }],
        ..Module::default()
    }
}

pub fn stmt(kind: StmtKind) -> Stmt {
    Stmt {
        header: Header::default(),
        kind,
    }
}

pub fn expr(ty: ValueType, kind: ExprKind) -> Expr {
    Expr::new(ty, kind)
}

pub fn int(value: i32) -> Expr {
    expr(INTEGER, ExprKind::Integer(value))
}

/// A local variable read; `symbol` counts from 1.
pub fn read(symbol: usize, ty: ValueType) -> Expr {
    expr(
        ty,
        ExprKind::Variable {
            symbol: SymbolId(symbol),
            thread_relative: false,
        },
    )
}

/// Code before the body of the `Sub` of [`module`] built with no options:
/// option word, source name, line 1, scope, procedure and argument list.
pub const PROLOGUE: &[u8] = &[
    0x4f, 0x1f, 0x80, 0x00, 0x04, 0x04, 0x80, // options
    0x4f, 0x02, 0x10, 0x00, // source
    0x4f, 0x01, 0x01, // line
    0x53, 0x53, // two scopes
    0x26, 0x13, 0x00, 0x46, 0x4c, // procedure, no arguments
    0x53,
];

/// Code after the body: the exit label, leaving the scopes and returning.
pub const EPILOGUE: &[u8] = &[0x29, 0x12, 0x00, 0x54, 0x02, 0x47, 0x54, 0x01, 0x54, 0x00];

pub fn build(module: &Module) -> IntermediateFiles {
    write_module(module, Flags::default(), b"m.bas")
}

/// The code of the body alone.
pub fn body_code(module: &Module) -> Vec<u8> {
    let files = build(module);
    let code = files.code.bytes();
    assert_eq!(&code[..PROLOGUE.len()], PROLOGUE);
    assert_eq!(&code[code.len() - EPILOGUE.len()..], EPILOGUE);
    code[PROLOGUE.len()..code.len() - EPILOGUE.len()].to_vec()
}

/// The code of one expression statement without its end marker. Symbol
/// numbers inside it start at 0x14.
pub fn expression_code(value: Expr, symbols: Vec<Symbol>) -> Vec<u8> {
    let body = vec![stmt(StmtKind::Call(value))];
    let mut code = body_code(&module(body, symbols));
    assert_eq!(code.pop(), Some(0x4b));
    code
}
