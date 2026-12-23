//! The import library written beside a program that exports symbols: an archive of three
//! objects that start, end and terminate the import table, and a short import member for each
//! export.

use crate::archive::MAGIC;
use crate::coff::{self, MACHINE_I386};
use crate::exports::{library_name, Table};
use crate::resolve::{text, Program};
use crate::{Input, LinkError, LinkOptions, Subsystem};

const FILE_HEADER: usize = 20;
const SECTION_HEADER: usize = 40;
const RELOCATION: usize = 10;
const MEMBER_HEADER: usize = 60;
const OPTIONAL_HEADER: usize = 224;
const DESCRIPTOR: usize = 20;
const MACHINE_32BIT: u16 = 0x100;
/// Identifies the librarian among the tools that built an image.
const LIBRARIAN_ID: u32 = 0x0004_20FF;
const ABSOLUTE: u16 = 0xFFFF;
const CLASS_SECTION: u8 = 0x68;
/// The longest member name a member header holds; its `/` is the sixteenth character.
const SHORT_NAME: usize = 15;
/// The objects that precede the export members.
const DESCRIPTOR_MEMBERS: usize = 3;
const NULL_DESCRIPTOR: &[u8] = b"__NULL_IMPORT_DESCRIPTOR";
const IMPORT_PREFIX: &[u8] = b"__imp_";

const DEBUG_FLAGS: u32 = 0x4210_0040;
const DATA_FLAGS_4: u32 = 0xC030_0040;
const DATA_FLAGS_2: u32 = 0xC020_0040;
/// The characteristics a section symbol carries as its value.
const SECTION_SYMBOL_VALUE: u32 = 0xC000_0040;

/// How the loader derives the imported name from the symbol name.
const BY_NAME: u16 = 1;
const WITHOUT_PREFIX: u16 = 2;
const UNDECORATED: u16 = 3;

/// The bytes of the import library, or `None` if the inputs export nothing.
pub fn import_library(
    options: &LinkOptions,
    inputs: &[Input],
) -> Result<Option<Vec<u8>>, LinkError> {
    if options.debug_info {
        unimplemented!("write CodeView debug information into the import library");
    }
    let program = Program::load(options, inputs)?;
    if program.exports.is_empty() {
        return Ok(None);
    }
    // The members are numbered in the order the librarian meets the exports.
    if !matches!(program.exporting_objects[..], [only] if only < program.command_line_objects) {
        unimplemented!("number the exports of several objects, or of a library member");
    }
    Library::new(&program.exports, options)?.write().map(Some)
}

struct Library<'a> {
    options: &'a LinkOptions,
    /// The exports in the order given, which numbers their members.
    exports: &'a [Vec<u8>],
    table: Table,
    dll_name: Vec<u8>,
    descriptor: Vec<u8>,
    thunk_data: Vec<u8>,
}

/// A symbol of the archive index, and the one based number of the member that defines it.
struct Public {
    name: Vec<u8>,
    member: usize,
}

impl<'a> Library<'a> {
    fn new(exports: &'a [Vec<u8>], options: &'a LinkOptions) -> Result<Self, LinkError> {
        let table = Table::new(exports, &options.output_name)?;
        if u16::try_from(exports.len() + DESCRIPTOR_MEMBERS).is_err() {
            return Err(LinkError::OutputTooLarge);
        }
        let (dll_name, base_name) = library_name(&options.output_name);
        let descriptor = format!("__IMPORT_DESCRIPTOR_{base_name}").into_bytes();
        let thunk_data = format!("\x7f{base_name}_NULL_THUNK_DATA").into_bytes();
        for name in &table.symbols {
            if *name == descriptor || name == NULL_DESCRIPTOR || *name == thunk_data {
                unimplemented!(
                    "export a name the import library defines itself: {}",
                    text(name)
                );
            }
            if let Some(rest) = name.strip_prefix(IMPORT_PREFIX) {
                if exports.iter().any(|other| other == rest) {
                    unimplemented!(
                        "export both a symbol and the name of its import pointer: {}",
                        text(name)
                    );
                }
            }
        }
        Ok(Library {
            options,
            exports,
            table,
            dll_name: dll_name.into_bytes(),
            descriptor,
            thunk_data,
        })
    }

    fn publics(&self) -> Vec<Public> {
        let mut publics: Vec<Public> = [
            self.descriptor.as_slice(),
            NULL_DESCRIPTOR,
            &self.thunk_data,
        ]
        .into_iter()
        .zip(1..)
        .map(|(name, member)| Public {
            name: name.to_vec(),
            member,
        })
        .collect();
        for (name, member) in self.exports.iter().zip(DESCRIPTOR_MEMBERS + 1..) {
            publics.push(Public {
                name: name.clone(),
                member,
            });
            publics.push(Public {
                name: [IMPORT_PREFIX, name].concat(),
                member,
            });
        }
        publics
    }

    fn write(&self) -> Result<Vec<u8>, LinkError> {
        let long_name = self.dll_name.len() > SHORT_NAME;
        let member_name = if long_name {
            b"/0".to_vec()
        } else {
            [self.dll_name.as_slice(), b"/"].concat()
        };
        // A long name is recorded in the debug information as it is in the member header.
        let object_name: &[u8] = if long_name { b"0" } else { &self.dll_name };

        // The members in file order, which is not the order of their numbers: export members
        // are written in the order of their symbol names.
        let mut bodies = vec![
            (1, self.import_descriptor(object_name)),
            (2, self.null_descriptor(object_name)),
            (3, self.null_thunk(object_name)),
        ];
        for (i, name) in self.table.symbols.iter().enumerate() {
            let given = self.exports.iter().position(|e| e == name);
            let number = DESCRIPTOR_MEMBERS + 1 + given.expect("the table lists the exports");
            bodies.push((number, self.short_import(i, name)));
        }

        let mut by_name = self.publics();
        by_name.sort_by(|a, b| a.name.cmp(&b.name));
        let mut by_member: Vec<&Public> = by_name.iter().collect();
        by_member.sort_by_key(|p| p.member);

        let strings: usize = by_name.iter().map(|p| p.name.len() + 1).sum();
        let first_size = 4 + 4 * by_name.len() + strings;
        let second_size = 4 + 4 * bodies.len() + 4 + 2 * by_name.len() + strings;
        let long_names_size = if long_name {
            self.dll_name.len() + 1
        } else {
            0
        };

        let space = |size: usize| MEMBER_HEADER + size.next_multiple_of(2);
        let mut at = MAGIC.len() + space(first_size) + space(second_size);
        if long_name {
            at += space(long_names_size);
        }
        let mut offsets = vec![0u32; bodies.len()];
        for (number, body) in &bodies {
            offsets[number - 1] = u32::try_from(at).map_err(|_| LinkError::OutputTooLarge)?;
            at += space(body.len());
        }

        let mut first = Vec::with_capacity(first_size);
        first.extend_from_slice(&(by_name.len() as u32).to_be_bytes());
        for public in &by_member {
            first.extend_from_slice(&offsets[public.member - 1].to_be_bytes());
        }
        for public in &by_member {
            put_name(&mut first, &public.name);
        }

        let mut second = Vec::with_capacity(second_size);
        put32(&mut second, offsets.len() as u32);
        for &offset in &offsets {
            put32(&mut second, offset);
        }
        put32(&mut second, by_name.len() as u32);
        for public in &by_name {
            put16(&mut second, public.member as u16);
        }
        for public in &by_name {
            put_name(&mut second, &public.name);
        }

        let mut out = MAGIC.to_vec();
        self.member(&mut out, b"/", &first);
        self.member(&mut out, b"/", &second);
        if long_name {
            let mut names = Vec::new();
            put_name(&mut names, &self.dll_name);
            self.member(&mut out, b"//", &names);
        }
        for (_, body) in &bodies {
            self.member(&mut out, &member_name, body);
        }
        Ok(out)
    }

    fn member(&self, out: &mut Vec<u8>, name: &[u8], body: &[u8]) {
        let start = out.len();
        out.extend_from_slice(name);
        out.resize(start + 16, b' ');
        let fields = format!(
            "{:<12}{:12}{:<8}{:<10}`\n",
            self.options.timestamp as i32,
            "",
            0,
            body.len()
        );
        out.extend_from_slice(fields.as_bytes());
        out.extend_from_slice(body);
        if !out.len().is_multiple_of(2) {
            out.push(b'\n');
        }
    }

    /// The object holding the directory entry of the DLL and its name.
    fn import_descriptor(&self, object_name: &[u8]) -> Vec<u8> {
        let debug = debug_symbols(object_name);
        let debug_at = FILE_HEADER + OPTIONAL_HEADER + 3 * SECTION_HEADER;
        let descriptor_at = debug_at + debug.len();
        let relocations_at = descriptor_at + DESCRIPTOR;
        let name_at = relocations_at + 3 * RELOCATION;
        let name_size = (self.dll_name.len() + 1).next_multiple_of(2);
        let symbols_at = name_at + name_size;

        let mut out = self.file_header(3, symbols_at, 8, OPTIONAL_HEADER);
        out.extend_from_slice(&self.optional_header());
        section_header(
            &mut out,
            b".debug$S",
            debug.len(),
            debug_at,
            0,
            0,
            DEBUG_FLAGS,
        );
        section_header(
            &mut out,
            b".idata$2",
            DESCRIPTOR,
            descriptor_at,
            relocations_at,
            3,
            DATA_FLAGS_4,
        );
        // The name section has no relocations but repeats the address of those before it.
        section_header(
            &mut out,
            b".idata$6",
            name_size,
            name_at,
            relocations_at,
            0,
            DATA_FLAGS_2,
        );
        out.extend_from_slice(&debug);
        out.resize(relocations_at, 0);
        // The name, the lookup table and the address table of the directory entry.
        for (at, symbol) in [(12, 3), (0, 4), (16, 5)] {
            put32(&mut out, at);
            put32(&mut out, symbol);
            put16(&mut out, coff::REL_DIR32NB);
        }
        out.extend_from_slice(&self.dll_name);
        out.resize(symbols_at, 0);

        let mut strings = Vec::new();
        let mut long = |name: &[u8]| {
            let offset = 4 + strings.len() as u32;
            put_name(&mut strings, name);
            offset
        };
        let descriptor = long(&self.descriptor);
        let null_descriptor = long(NULL_DESCRIPTOR);
        let thunk_data = long(&self.thunk_data);

        compiler_symbol(&mut out);
        long_symbol(&mut out, descriptor, 2, coff::CLASS_EXTERNAL);
        short_symbol(
            &mut out,
            b".idata$2",
            SECTION_SYMBOL_VALUE,
            2,
            CLASS_SECTION,
        );
        short_symbol(&mut out, b".idata$6", 0, 3, coff::CLASS_STATIC);
        for name in [b".idata$4", b".idata$5"] {
            short_symbol(&mut out, name, SECTION_SYMBOL_VALUE, 0, CLASS_SECTION);
        }
        long_symbol(&mut out, null_descriptor, 0, coff::CLASS_EXTERNAL);
        long_symbol(&mut out, thunk_data, 0, coff::CLASS_EXTERNAL);
        string_table(&mut out, &strings);
        out
    }

    /// The object holding the empty entry that ends the import directory.
    fn null_descriptor(&self, object_name: &[u8]) -> Vec<u8> {
        let debug = debug_symbols(object_name);
        let debug_at = FILE_HEADER + 2 * SECTION_HEADER;
        let data_at = debug_at + debug.len();
        let symbols_at = data_at + DESCRIPTOR;

        let mut out = self.file_header(2, symbols_at, 2, 0);
        section_header(
            &mut out,
            b".debug$S",
            debug.len(),
            debug_at,
            0,
            0,
            DEBUG_FLAGS,
        );
        section_header(
            &mut out,
            b".idata$3",
            DESCRIPTOR,
            data_at,
            0,
            0,
            DATA_FLAGS_4,
        );
        out.extend_from_slice(&debug);
        out.resize(symbols_at, 0);
        compiler_symbol(&mut out);
        long_symbol(&mut out, 4, 2, coff::CLASS_EXTERNAL);
        let mut strings = Vec::new();
        put_name(&mut strings, NULL_DESCRIPTOR);
        string_table(&mut out, &strings);
        out
    }

    /// The object holding the zero entries that end the tables of the DLL.
    fn null_thunk(&self, object_name: &[u8]) -> Vec<u8> {
        let debug = debug_symbols(object_name);
        let debug_at = FILE_HEADER + 3 * SECTION_HEADER;
        let addresses_at = debug_at + debug.len();
        let lookup_at = addresses_at + 4;
        let symbols_at = lookup_at + 4;

        let mut out = self.file_header(3, symbols_at, 2, 0);
        section_header(
            &mut out,
            b".debug$S",
            debug.len(),
            debug_at,
            0,
            0,
            DEBUG_FLAGS,
        );
        section_header(&mut out, b".idata$5", 4, addresses_at, 0, 0, DATA_FLAGS_4);
        section_header(&mut out, b".idata$4", 4, lookup_at, 0, 0, DATA_FLAGS_4);
        out.extend_from_slice(&debug);
        out.resize(symbols_at, 0);
        compiler_symbol(&mut out);
        long_symbol(&mut out, 4, 2, coff::CLASS_EXTERNAL);
        let mut strings = Vec::new();
        put_name(&mut strings, &self.thunk_data);
        string_table(&mut out, &strings);
        out
    }

    /// The header of the member that imports the `i`th symbol in name order.
    fn short_import(&self, i: usize, symbol: &[u8]) -> Vec<u8> {
        // The position of the name in the name table of the DLL.
        let hint = self
            .table
            .names
            .iter()
            .position(|&(_, ordinal)| usize::from(ordinal) == i)
            .expect("the name table lists every ordinal");
        let name_type = match symbol.first() {
            _ if symbol.contains(&b'@') => BY_NAME,
            Some(b'?') => UNDECORATED,
            Some(b'_') => WITHOUT_PREFIX,
            _ => BY_NAME,
        };
        let size = symbol.len() + self.dll_name.len() + 2;

        let mut out = Vec::new();
        put16(&mut out, 0);
        put16(&mut out, 0xFFFF);
        put16(&mut out, 0);
        put16(&mut out, MACHINE_I386);
        put32(&mut out, self.options.timestamp);
        put32(&mut out, size as u32);
        put16(&mut out, hint as u16);
        put16(&mut out, name_type << 2);
        put_name(&mut out, symbol);
        put_name(&mut out, &self.dll_name);
        out
    }

    fn file_header(
        &self,
        sections: u16,
        symbols_at: usize,
        symbols: u32,
        optional_header: usize,
    ) -> Vec<u8> {
        let mut out = Vec::new();
        put16(&mut out, MACHINE_I386);
        put16(&mut out, sections);
        put32(&mut out, self.options.timestamp);
        put32(&mut out, symbols_at as u32);
        put32(&mut out, symbols);
        put16(&mut out, optional_header as u16);
        put16(&mut out, MACHINE_32BIT);
        out
    }

    /// The optional header the first object carries: the librarian's defaults, with the
    /// subsystem it is told.
    fn optional_header(&self) -> [u8; OPTIONAL_HEADER] {
        let mut header = [0; OPTIONAL_HEADER];
        let mut set = |at: usize, bytes: &[u8]| header[at..at + bytes.len()].copy_from_slice(bytes);
        set(0, &0x10Bu16.to_le_bytes());
        set(2, &[6, 0]); // linker version
        set(32, &0x1000u32.to_le_bytes()); // section alignment
        set(36, &0x200u32.to_le_bytes()); // file alignment
        set(40, &4u16.to_le_bytes()); // operating system version
        let version = self.options.subsystem_version;
        if version.major != 0 {
            set(48, &version.major.to_le_bytes());
            set(50, &version.minor.to_le_bytes());
        }
        // The linker names the other of the two subsystems to the librarian.
        let subsystem: u16 = match self.options.subsystem {
            Subsystem::Windows => 3,
            Subsystem::Console => 2,
        };
        set(68, &subsystem.to_le_bytes());
        set(72, &0x10_0000u32.to_le_bytes()); // stack reserve
        set(76, &0x1000u32.to_le_bytes()); // stack commit
        set(80, &0x10_0000u32.to_le_bytes()); // heap reserve
        set(84, &0x1000u32.to_le_bytes()); // heap commit
        set(92, &16u32.to_le_bytes()); // data directories
        header
    }
}

/// The symbolic debugging section of each object: its name and the tool that made it.
fn debug_symbols(object_name: &[u8]) -> Vec<u8> {
    const OBJECT_NAME: u16 = 0x0009;
    const COMPILE: u16 = 0x1013;
    const TOOL: &[u8] = b"Microsoft (R) LINK";
    let mut out = Vec::new();
    put32(&mut out, 2);
    put16(&mut out, object_name.len() as u16 + 7);
    put16(&mut out, OBJECT_NAME);
    put32(&mut out, 0);
    out.push(object_name.len() as u8);
    out.extend_from_slice(object_name);
    put16(&mut out, 40);
    put16(&mut out, COMPILE);
    put32(&mut out, 7); // language: linker
    put16(&mut out, 3); // machine
    out.extend_from_slice(&[0; 6]); // front end version
    out.extend_from_slice(&[6, 0, 0, 0, 0xFF, 0x20]); // back end version
    out.push(TOOL.len() as u8);
    put_name(&mut out, TOOL);
    out
}

fn section_header(
    out: &mut Vec<u8>,
    name: &[u8; 8],
    size: usize,
    data_at: usize,
    relocations_at: usize,
    relocations: u16,
    flags: u32,
) {
    out.extend_from_slice(name);
    put32(out, 0);
    put32(out, 0);
    put32(out, size as u32);
    put32(out, data_at as u32);
    put32(out, relocations_at as u32);
    put32(out, 0);
    put16(out, relocations);
    put16(out, 0);
    put32(out, flags);
}

fn short_symbol(out: &mut Vec<u8>, name: &[u8; 8], value: u32, section: u16, class: u8) {
    out.extend_from_slice(name);
    put32(out, value);
    put16(out, section);
    put16(out, 0);
    out.push(class);
    out.push(0);
}

/// A symbol whose name is in the string table, even one short enough for the record.
fn long_symbol(out: &mut Vec<u8>, offset: u32, section: u16, class: u8) {
    let mut name = [0; 8];
    name[4..].copy_from_slice(&offset.to_le_bytes());
    short_symbol(out, &name, 0, section, class);
}

fn compiler_symbol(out: &mut Vec<u8>) {
    short_symbol(out, b"@comp.id", LIBRARIAN_ID, ABSOLUTE, coff::CLASS_STATIC);
}

fn string_table(out: &mut Vec<u8>, strings: &[u8]) {
    put32(out, 4 + strings.len() as u32);
    out.extend_from_slice(strings);
}

fn put_name(out: &mut Vec<u8>, name: &[u8]) {
    out.extend_from_slice(name);
    out.push(0);
}

fn put16(out: &mut Vec<u8>, value: u16) {
    out.extend_from_slice(&value.to_le_bytes());
}

fn put32(out: &mut Vec<u8>, value: u32) {
    out.extend_from_slice(&value.to_le_bytes());
}
