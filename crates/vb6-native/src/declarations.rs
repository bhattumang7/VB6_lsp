//! Variable, procedure and name records.

use crate::stream::Stream;
use crate::tree::{ExternalId, SymbolId, SymbolKind, SymbolName, Variable};
use crate::writer::{kind_code, Writer};

/// Which of the two files a variable is declared in.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Target {
    Globals,
    Symbols,
}

/// How a variable is being declared.
#[derive(Clone, Copy, Debug)]
pub(crate) struct Declaration {
    pub(crate) scope: u8,
    pub(crate) parameter: bool,
    /// The storage holds an address.
    pub(crate) by_address: bool,
    pub(crate) external: bool,
}

impl Declaration {
    /// A variable of another scope, declared once at the end of the module.
    pub(crate) const EXTERNAL: Declaration = Declaration {
        scope: 0,
        parameter: false,
        by_address: false,
        external: true,
    };
}

fn write_name(stream: &mut Stream, name: &SymbolName) {
    let text = match name.text.split_first() {
        Some((b'_', rest)) if name.decorated => rest,
        _ => &name.text,
    };
    stream.name(text);
}

impl Writer<'_> {
    fn stream(&mut self, target: Target) -> &mut Stream {
        match target {
            Target::Globals => &mut self.out.globals,
            Target::Symbols => &mut self.out.symbols,
        }
    }

    pub(crate) fn variable(&mut self, target: Target, id: SymbolId, how: Declaration) {
        let module = self.module;
        let symbol = &module.symbols[id.0];
        let SymbolKind::Variable(variable) = &symbol.kind else {
            panic!("symbol {} is declared as a variable but is not one", id.0);
        };
        let &Variable {
            ty,
            debug_type,
            procedure_scoped,
            by_reference,
            shared,
            record_instance,
            underscore_name,
        } = variable;

        let mut kind = if how.by_address {
            3
        } else {
            kind_code(ty.class)
        };
        let mut size = ty.size;
        if procedure_scoped && how.by_address {
            kind = 3;
            size = 4;
        }
        let automatic = procedure_scoped && !by_reference;
        let storage = match (automatic, how.parameter) {
            (false, _) => 2,
            (true, false) => 1,
            (true, true) => 3,
        };
        let linkage = if how.external {
            2
        } else if shared || procedure_scoped {
            4
        } else {
            1
        };
        let attribute = if automatic {
            if underscore_name {
                0x26
            } else {
                0
            }
        } else if !record_instance && shared {
            0x24
        } else {
            0
        };

        let stream = self.stream(target);
        stream.byte(1);
        stream.byte(how.scope);
        let number = self.symbol_number(id);
        let stream = self.stream(target);
        stream.id(number);
        stream.byte(attribute);
        write_name(stream, &symbol.name);
        stream.compact(kind as i32);
        stream.byte(0);
        stream.byte(storage);
        stream.byte(linkage);
        stream.signed(size as i32);
        stream.id(0x100);
        let type_index = self.type_index(debug_type);
        self.stream(target).signed(type_index as i32);
    }

    /// The flags and result of a procedure record that follow from its
    /// signature: (result kind, result size, flags).
    fn signature(&self, id: SymbolId) -> (u32, u32, u32) {
        let SymbolKind::Procedure(signature) = &self.module.symbols[id.0].kind else {
            panic!("symbol {} is used as a procedure but is not one", id.0);
        };
        let (kind, size) = if signature.object_method {
            (1, 4)
        } else {
            match signature.return_type {
                Some(ty) => (kind_code(ty.class), ty.size),
                None => (7, 0),
            }
        };
        let mut flags = u32::from(convention_code(signature.calling_convention)) | 1;
        if size != 0 {
            flags |= 0x2000;
        }
        if signature.forward_declared {
            flags |= 0x10000;
        }
        (kind, size, flags)
    }

    fn procedure_record(&mut self, id: SymbolId, tag: u8, form: u8, flags: u32) {
        let (kind, size, signature_flags) = self.signature(id);
        let number = self.symbol_number(id);
        let name = &self.module.symbols[id.0].name;
        let globals = &mut self.out.globals;
        globals.byte(tag);
        globals.id(number);
        globals.byte(0);
        write_name(globals, name);
        globals.short(kind);
        globals.byte(form);
        globals.signed(size as i32);
        globals.id(flags | signature_flags);
    }

    /// The record of a procedure compiled in this module.
    pub(crate) fn defined_procedure(&mut self, id: SymbolId, flags: u32, section: u32) {
        self.procedure_record(id, 0x0e, 5, flags);
        if (flags & 0x200) != 0 {
            self.out.globals.id(section);
        }
        self.out.globals.signed(0);
    }

    /// The record of a procedure that is only referred to.
    pub(crate) fn external_procedure(&mut self, id: SymbolId) {
        let SymbolKind::Procedure(signature) = &self.module.symbols[id.0].kind else {
            panic!("symbol {} is used as a procedure but is not one", id.0);
        };
        let special = self.flags.fast_code && !signature.instance_bound && signature.special_form;
        self.procedure_record(id, 4, if special { 10 } else { 4 }, 0);
        self.out.globals.signed(0);
    }

    pub(crate) fn external_name(&mut self, id: ExternalId) {
        let module = self.module;
        let external = &module.externals[id.0];
        let number = self.external_number(id);
        let globals = &mut self.out.globals;
        globals.byte(1);
        globals.byte(0);
        globals.id(number);
        globals.byte(0);
        globals.name(external.decorated.get(1..).unwrap_or_default());
        globals.compact(6);
        globals.byte(0);
        globals.byte(2);
        globals.byte(2);
        globals.signed(1);
        globals.id(0x2100);
        let type_index = match external.module_type {
            Some(ty) if self.flags.debug_info => {
                let crate::tree::TypeDef::Record {
                    name,
                    size,
                    members,
                } = &module.types[ty.0]
                else {
                    panic!("the module's own type must be a record");
                };
                self.types.record(&module.types, None, name, *size, members)
            }
            _ => 0,
        };
        self.out.globals.signed(type_index as i32);
    }
}

/// The code of a calling convention in procedure records and calls.
pub(crate) fn convention_code(convention: u8) -> u8 {
    match convention {
        1 => 0,
        6 => 0x18,
        _ => 0x10,
    }
}
