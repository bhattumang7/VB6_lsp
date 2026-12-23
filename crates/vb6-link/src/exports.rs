//! The export table of a program that exports symbols.

use crate::coff::{self, Object, Relocation, Section, Symbol};
use crate::resolve::{internal_name, text, Definition, Program};
use crate::{LinkError, LinkOptions};

/// Identifies the librarian, which makes the export table, among the tools that built the image.
const LIBRARIAN_ID: u32 = 0x0004_20FF;
const DIRECTORY: usize = 40;
const ORDINAL_BASE: u32 = 1;

/// Adds the object holding `.edata`, if anything is exported. Ordinals are given in the order
/// of the decorated names; the name table is in the order of the exported names.
pub(crate) fn add(program: &mut Program, options: &LinkOptions) -> Result<(), LinkError> {
    if program.exports.is_empty() {
        return Ok(());
    }
    let mut exports = program.exports.clone();
    exports.sort_by_cached_key(|name| internal_name(name));
    let count = exports.len();
    let Ok(count16) = u16::try_from(count) else {
        return Err(LinkError::OutputTooLarge);
    };

    let functions = DIRECTORY;
    let name_pointers = functions + 4 * count;
    let ordinals = name_pointers + 4 * count;
    let mut data = vec![0; ordinals + 2 * count];
    let dll_name = data.len();
    data.extend_from_slice(options.output_name.as_bytes());
    data.push(0);
    let mut names = Vec::with_capacity(count);
    for (i, name) in exports.iter().enumerate() {
        names.push((name.as_slice(), data.len(), i as u16));
        data.extend_from_slice(name);
        data.push(0);
    }
    if !data.len().is_multiple_of(2) {
        data.push(0);
    }
    names.sort();

    // The decorated symbol if the program has it, else the name as given.
    let mut symbols = Vec::with_capacity(count);
    for name in &exports {
        let internal = internal_name(name);
        if program.globals.contains_key(&internal) {
            symbols.push(internal);
            continue;
        }
        // It may also name a stdcall symbol without its argument size.
        let mut stdcall = internal.clone();
        stdcall.push(b'@');
        if !program.globals.contains_key(name)
            && program.globals.keys().any(|g| g.starts_with(&stdcall))
        {
            unimplemented!("export the stdcall symbol for {}", text(name));
        }
        symbols.push(name.clone());
    }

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
    data[20..24].copy_from_slice(&u32::from(count16).to_le_bytes());
    data[24..28].copy_from_slice(&u32::from(count16).to_le_bytes());
    put(&mut data, 12, dll_name as u32, 0);
    put(&mut data, 28, functions as u32, 0);
    put(&mut data, 32, name_pointers as u32, 0);
    put(&mut data, 36, ordinals as u32, 0);
    for (i, symbol) in symbols.iter().enumerate() {
        put(&mut data, functions + 4 * i, 0, i + 1);
        table.push(Some(Symbol {
            name: symbol.clone(),
            value: 0,
            section: coff::UNDEFINED_SECTION,
            class: coff::CLASS_EXTERNAL,
            weak: None,
        }));
    }
    for (i, &(_, name, ordinal)) in names.iter().enumerate() {
        put(&mut data, name_pointers + 4 * i, name as u32, 0);
        let at = ordinals + 2 * i;
        data[at..at + 2].copy_from_slice(&ordinal.to_le_bytes());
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
