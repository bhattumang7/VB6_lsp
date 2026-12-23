//! The export table of a program that exports symbols.

use crate::coff::{self, Object, Relocation, Section, Symbol};
use crate::resolve::{Definition, Program};
use crate::{LinkError, LinkOptions};

/// Identifies the librarian, which makes the export table, among the tools that built the image.
const LIBRARIAN_ID: u32 = 0x0004_20FF;
const DIRECTORY: usize = 40;
const ORDINAL_BASE: u32 = 1;

/// The export directory and the tables it points to, as the librarian lays them out.
pub(crate) struct Table {
    /// The names of the symbols, in name order, which is the order of the ordinals.
    pub(crate) symbols: Vec<Vec<u8>>,
    /// The directory and the name pointers are zero; the ordinals and strings are filled in.
    pub(crate) data: Vec<u8>,
    pub(crate) functions: usize,
    pub(crate) name_pointers: usize,
    pub(crate) ordinals: usize,
    pub(crate) dll_name: usize,
    /// The name table in its own order: where each name is, and its ordinal less the base.
    pub(crate) names: Vec<(u32, u16)>,
}

/// The name a program exports for the symbol `name`. A name with `@` is exported whole; from
/// any other, one leading `_` or `?` is dropped.
fn exported_name(name: &[u8]) -> &[u8] {
    match name.split_first() {
        Some((b'_' | b'?', rest)) if !name.contains(&b'@') => rest,
        _ => name,
    }
}

/// The name the export table records for the program, and that name without its extension.
/// An output name without an extension is recorded with `.dll`.
pub(crate) fn library_name(output_name: &str) -> (String, &str) {
    match output_name.rsplit_once('.') {
        Some((base, _)) => (output_name.to_string(), base),
        None => (format!("{output_name}.dll"), output_name),
    }
}

impl Table {
    pub(crate) fn new(exports: &[Vec<u8>], output_name: &str) -> Result<Table, LinkError> {
        let mut exports = exports.to_vec();
        exports.sort();
        let count = exports.len();
        if u16::try_from(count).is_err() {
            return Err(LinkError::OutputTooLarge);
        }

        let functions = DIRECTORY;
        let name_pointers = functions + 4 * count;
        let ordinals = name_pointers + 4 * count;
        let mut data = vec![0; ordinals + 2 * count];
        let dll_name = data.len();
        data.extend_from_slice(library_name(output_name).0.as_bytes());
        data.push(0);
        let mut names = Vec::with_capacity(count);
        for (i, name) in exports.iter().enumerate() {
            let name = exported_name(name);
            names.push((name, data.len() as u32, i as u16));
            data.extend_from_slice(name);
            data.push(0);
        }
        // An exchange sort: it decides the order of names that are equal. It leaves names
        // already in order as they are.
        if !names.is_sorted_by_key(|name| name.0) {
            for i in 0..count {
                for j in i + 1..count {
                    if names[j].0 < names[i].0 {
                        names.swap(i, j);
                    }
                }
            }
        }
        for (i, &(_, _, ordinal)) in names.iter().enumerate() {
            let at = ordinals + 2 * i;
            data[at..at + 2].copy_from_slice(&ordinal.to_le_bytes());
        }

        Ok(Table {
            names: names.iter().map(|&(_, at, o)| (at, o)).collect(),
            symbols: exports,
            data,
            functions,
            name_pointers,
            ordinals,
            dll_name,
        })
    }
}

/// Adds the object holding `.edata`, if anything is exported. Ordinals are given in the order
/// of the symbol names; the name table is in the order of the exported names.
pub(crate) fn add(program: &mut Program, options: &LinkOptions) -> Result<(), LinkError> {
    if program.exports.is_empty() {
        return Ok(());
    }
    let layout = Table::new(&program.exports, &options.output_name)?;
    let count = layout.symbols.len();
    let Table {
        functions,
        name_pointers,
        ordinals,
        dll_name,
        ..
    } = layout;
    let mut data = layout.data;

    // Symbol 0 names the section itself; symbol i + 1 is the i-th exported symbol.
    let mut table = vec![Some(Symbol {
        name: b".edata".to_vec(),
        value: 0,
        section: 1,
        class: coff::CLASS_STATIC,
        weak: None,
    })];
    let mut relocations = Vec::new();
    let mut put = |data: &mut Vec<u8>, at: usize, value: u32, symbol: usize| {
        data[at..at + 4].copy_from_slice(&value.to_le_bytes());
        relocations.push(Relocation {
            offset: at as u32,
            symbol,
            kind: coff::REL_DIR32NB,
        });
    };
    data[4..8].copy_from_slice(&options.timestamp.to_le_bytes());
    data[16..20].copy_from_slice(&ORDINAL_BASE.to_le_bytes());
    data[20..24].copy_from_slice(&(count as u32).to_le_bytes());
    data[24..28].copy_from_slice(&(count as u32).to_le_bytes());
    put(&mut data, 12, dll_name as u32, 0);
    put(&mut data, 28, functions as u32, 0);
    put(&mut data, 32, name_pointers as u32, 0);
    put(&mut data, 36, ordinals as u32, 0);
    for (i, symbol) in layout.symbols.iter().enumerate() {
        put(&mut data, functions + 4 * i, 0, i + 1);
        table.push(Some(Symbol {
            name: symbol.clone(),
            value: 0,
            section: coff::UNDEFINED_SECTION,
            class: coff::CLASS_EXTERNAL,
            weak: None,
        }));
    }
    for (i, &(name, _)) in layout.names.iter().enumerate() {
        put(&mut data, name_pointers + 4 * i, name, 0);
    }

    let size = data.len() as u32;
    let object = Object {
        name: "export table".to_string(),
        sections: vec![Section {
            name: b".edata".to_vec(),
            characteristics: coff::INITIALIZED | coff::READ,
            data,
            size,
            relocations,
            comdat: None,
            removed: false,
        }],
        symbols: table,
        comp_id: LIBRARIAN_ID,
    };
    insert(program, object);
    Ok(())
}

/// Puts the object after those of the command line, moving the definitions of later ones up.
fn insert(program: &mut Program, object: Object) {
    let at = program.command_line_objects;
    for definition in program.globals.values_mut() {
        if let Definition::Section { at: (o, _), .. } = definition {
            if *o >= at {
                *o += 1;
            }
        }
    }
    program.objects.insert(at, object);
}
