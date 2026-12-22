//! The state shared by everything written for one module, the frame-wide
//! numbering and the small record forms.

use std::collections::HashMap;

use crate::debug_types::DebugTypes;
use crate::stream::Stream;
use crate::tree::{Class, ExternalId, Module, SymbolId, SymbolKind, TypeId, ValueType};
use crate::Flags;

/// The first number handed to a symbol, label or temporary.
const FIRST_NUMBER: u32 = 0x10;

/// The kind code written for a value of `class`.
pub(crate) fn kind_code(class: Class) -> u32 {
    match class.0 {
        2 => 7,
        3 | 4 | 6 | 8 | 13 | 26 => 1,
        5 | 7 | 9 => 2,
        10..=12 => 5,
        15 | 17..=20 => 6,
        16 | 22 | 23 => 3,
        _ => 0,
    }
}

/// Something that needs a declaration in the globals file.
#[derive(Clone, Copy, Debug)]
pub(crate) enum Deferred {
    Symbol(SymbolId),
    Name(ExternalId),
}

/// The five files of one module.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct IntermediateFiles {
    pub globals: Stream,
    pub symbols: Stream,
    pub code: Stream,
    pub initializers: Stream,
    pub debug: Stream,
}

pub(crate) struct Writer<'m> {
    pub(crate) module: &'m Module,
    pub(crate) flags: Flags,
    pub(crate) out: IntermediateFiles,
    pub(crate) types: DebugTypes,
    next_number: u32,
    symbol_numbers: HashMap<SymbolId, u32>,
    external_numbers: HashMap<ExternalId, u32>,
    pub(crate) deferred: Vec<Deferred>,
    /// Scope depth of the current procedure.
    pub(crate) depth: u8,
}

impl<'m> Writer<'m> {
    pub(crate) fn new(module: &'m Module, flags: Flags) -> Self {
        Writer {
            module,
            flags,
            out: IntermediateFiles::default(),
            types: DebugTypes::new(),
            next_number: FIRST_NUMBER,
            symbol_numbers: HashMap::new(),
            external_numbers: HashMap::new(),
            deferred: Vec::new(),
            depth: 0,
        }
    }

    pub(crate) fn next_number(&self) -> u32 {
        self.next_number
    }

    pub(crate) fn allocate(&mut self) -> u32 {
        let number = self.next_number;
        self.next_number += 1;
        number
    }

    /// The number of a symbol, assigned on first use.
    pub(crate) fn symbol_number(&mut self, id: SymbolId) -> u32 {
        if let Some(&number) = self.symbol_numbers.get(&id) {
            return number;
        }
        let number = self.allocate();
        self.symbol_numbers.insert(id, number);
        let symbol = &self.module.symbols[id.0];
        if symbol.declare_in_globals && !matches!(symbol.kind, SymbolKind::Label(_)) {
            self.deferred.push(Deferred::Symbol(id));
        }
        number
    }

    pub(crate) fn forget_symbol(&mut self, id: SymbolId) {
        self.symbol_numbers.remove(&id);
    }

    pub(crate) fn external_number(&mut self, id: ExternalId) -> u32 {
        if let Some(&number) = self.external_numbers.get(&id) {
            return number;
        }
        let number = self.allocate();
        self.external_numbers.insert(id, number);
        self.deferred.push(Deferred::Name(id));
        number
    }

    /// The debug type number, or 0 when no debug information is wanted.
    pub(crate) fn type_index(&mut self, id: Option<TypeId>) -> u32 {
        match id {
            Some(id) if self.flags.debug_info => self.types.index(&self.module.types, id),
            _ => 0,
        }
    }

    /// Writes a new frame label or variable of the given kind.
    pub(crate) fn slot(&mut self, size: u8, kind: u8) -> u32 {
        let number = self.allocate();
        self.identifier(number, kind, size);
        number
    }

    pub(crate) fn identifier(&mut self, number: u32, kind: u8, size: u8) {
        let depth = self.depth;
        let sy = &mut self.out.symbols;
        sy.byte(3);
        sy.byte(depth);
        sy.id(number);
        sy.byte(kind);
        sy.byte(0);
        sy.byte(1);
        sy.byte(size);
    }

    /// Declares an unnamed temporary variable.
    pub(crate) fn temporary(&mut self, ty: ValueType, flags: u32) -> u32 {
        let number = self.allocate();
        let depth = self.depth;
        let sy = &mut self.out.symbols;
        sy.byte(1);
        sy.byte(depth);
        sy.id(number);
        sy.byte(0x24);
        sy.byte(0);
        sy.compact(kind_code(ty.class) as i32);
        sy.byte(0);
        sy.byte(1);
        sy.byte(4);
        sy.signed(ty.size as i32);
        sy.id(flags | 0x100);
        sy.signed(0);
        number
    }

    /// Declares the data block that the initializer file then fills.
    pub(crate) fn data_block(&mut self, number: u32, size: u32) {
        let depth = self.depth;
        let sy = &mut self.out.symbols;
        sy.byte(1);
        sy.byte(depth);
        sy.id(number);
        sy.byte(0x24);
        sy.byte(0);
        sy.compact(6);
        sy.byte(0);
        sy.byte(4);
        sy.byte(4);
        sy.signed(size as i32);
        sy.id(0x2180);
        sy.signed(0);

        let data = &mut self.out.initializers;
        data.byte(0);
        data.id(number);
        data.signed(0);
    }

    /// An initializer item holding the address of a symbol.
    pub(crate) fn address_item(&mut self, number: u32) {
        let data = &mut self.out.initializers;
        data.byte(2);
        data.id(number);
        data.signed(0);
        data.byte(4);
    }

    /// An initializer item holding a dword.
    pub(crate) fn dword_item(&mut self, value: u32) {
        let data = &mut self.out.initializers;
        data.byte(3);
        data.compact(4);
        data.dword(value);
    }
}
