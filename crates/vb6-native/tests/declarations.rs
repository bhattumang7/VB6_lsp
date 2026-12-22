mod common;

use common::*;
use vb6_native::*;

fn shared_data(text: &str, decorated: bool, variable: Variable) -> Symbol {
    Symbol {
        name: SymbolName {
            text: text.as_bytes().to_vec(),
            decorated,
        },
        declare_in_globals: true,
        kind: SymbolKind::Variable(variable),
    }
}

/// The record of `symbol` in the globals file when the body reads it.
fn declared(symbol: Symbol, flags: Flags) -> Vec<u8> {
    let body = vec![stmt(StmtKind::Call(read(1, LONG)))];
    let files = write_module(&module(body, vec![symbol]), flags, b"m.bas");
    let globals = files.globals.bytes();
    // After the header, the names and the 20-byte procedure record.
    globals[7 + 4 + 8 + 9 + 13 + 20..globals.len() - 4].to_vec()
}

#[test]
fn data_of_another_scope() {
    let base = Variable {
        ty: LONG,
        ..Variable::default()
    };
    // tag, scope, number, attribute, name, kind, 0, storage, linkage, size,
    // flags, type
    let record = |attribute: u8, text: &str, kind: u8, size: u8| {
        let mut bytes = vec![1, 0, 0x14, 0, attribute];
        bytes.extend(text.as_bytes());
        bytes.extend([0, kind, 0, 2, 2, size, 0x00, 0x01, 0]);
        bytes
    };
    let of = |variable: Variable, text, decorated| {
        declared(shared_data(text, decorated, variable), Flags::default())
    };
    assert_eq!(of(base.clone(), "_v", false), record(0, "_v", 1, 4));
    // Only one leading underscore of a decorated name goes.
    assert_eq!(of(base.clone(), "__v", true), record(0, "_v", 1, 4));
    assert_eq!(of(base.clone(), "v", true), record(0, "v", 1, 4));

    let shared = Variable {
        shared: true,
        ..base.clone()
    };
    assert_eq!(of(shared.clone(), "v", false), record(0x24, "v", 1, 4));
    let record_instance = Variable {
        record_instance: true,
        ..shared
    };
    assert_eq!(of(record_instance, "v", false), record(0, "v", 1, 4));
    // A by-reference procedure variable reached from outside keeps storage 2.
    let reference = Variable {
        procedure_scoped: true,
        by_reference: true,
        underscore_name: true,
        ..base
    };
    assert_eq!(of(reference, "v", false), record(0, "v", 1, 4));
}

#[test]
fn procedure_variables() {
    let local = |symbol: Variable, parameter: bool, by_value: bool| {
        let mut module = module(
            Vec::new(),
            vec![Symbol {
                name: name("v"),
                declare_in_globals: false,
                kind: SymbolKind::Variable(symbol),
            }],
        );
        if parameter {
            module.procedures[0].parameters = vec![Parameter {
                symbol: SymbolId(1),
                hidden: false,
                by_value,
                single_slot: false,
            }];
        } else {
            module.procedures[0].locals = vec![Local {
                symbol: SymbolId(1),
                zero_fill: false,
            }];
        }
        let files = build(&module);
        // Past the scope records and the exit label.
        let start = if parameter { 10 } else { 12 };
        files.symbols.bytes()[start..start + 15].to_vec()
    };
    let base = Variable {
        ty: INTEGER,
        procedure_scoped: true,
        ..Variable::default()
    };
    let record = |scope, attribute, kind, storage, linkage, size| {
        vec![
            1, scope, 0x13, 0, attribute, b'v', 0, kind, 0, storage, linkage, size, 0, 1, 0,
        ]
    };
    assert_eq!(local(base.clone(), false, false), record(2, 0, 1, 1, 4, 2));
    let temporary = Variable {
        underscore_name: true,
        ..base.clone()
    };
    assert_eq!(local(temporary, false, false), record(2, 0x26, 1, 1, 4, 2));
    let alias = Variable {
        by_reference: true,
        underscore_name: true,
        ..base.clone()
    };
    assert_eq!(local(alias, false, false), record(2, 0, 1, 2, 4, 2));
    assert_eq!(local(base.clone(), true, true), record(1, 0, 1, 3, 4, 2));
    // Passed by reference the storage is an address.
    assert_eq!(local(base, true, false), record(1, 0, 3, 3, 4, 4));
}

fn procedure(signature: Signature) -> Symbol {
    Symbol {
        name: name("f"),
        declare_in_globals: true,
        kind: SymbolKind::Procedure(signature),
    }
}

#[test]
fn referenced_procedures() {
    let fast = Flags {
        fast_code: true,
        ..Flags::default()
    };
    let base = Signature {
        calling_convention: 4,
        special_form: true,
        ..Signature::default()
    };
    // tag, number, 0, name, kind, form, size, flags, 0
    let record = |kind: u8, form: u8, size: u8, flags: u16| {
        let [low, high] = flags.to_le_bytes();
        vec![4, 0x14, 0, 0, b'f', 0, kind, form, size, low, high, 0]
    };
    let of = |signature: &Signature, flags| declared(procedure(signature.clone()), flags);
    assert_eq!(of(&base, Flags::default()), record(7, 4, 0, 0x11));
    assert_eq!(of(&base, fast), record(7, 10, 0, 0x11));
    let bound = Signature {
        instance_bound: true,
        ..base.clone()
    };
    assert_eq!(of(&bound, fast), record(7, 4, 0, 0x11));
    let plain = Signature {
        special_form: false,
        ..base.clone()
    };
    assert_eq!(of(&plain, fast), record(7, 4, 0, 0x11));

    let function = Signature {
        return_type: Some(ValueType::new(Class::DOUBLE, 8)),
        calling_convention: 6,
        ..Signature::default()
    };
    assert_eq!(of(&function, Flags::default()), record(5, 4, 8, 0x2019));
    let method = Signature {
        object_method: true,
        calling_convention: 1,
        ..Signature::default()
    };
    assert_eq!(of(&method, Flags::default()), record(1, 4, 4, 0x2001));
}
