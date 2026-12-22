//! The program header the runtime is started with, and the strings behind it.

use vb6_formats::vbp::ProjectType;
use vb6_object::{Anchor, SectionId};

use super::record::{until_nul, Buffer, Fixup, Record, Reference};
use crate::options::is_multithreaded;
use crate::settings::ProjectSettings;

pub const HEADER_LENGTH: usize = 0x78;
const SIGNATURE: &[u8; 4] = b"VB5!";
const RUNTIME_BUILD: u16 = 0x2636;
const RUNTIME_REVISION: u16 = 0x000A;
/// The longest project name the header keeps, in bytes.
pub const PROJECT_NAME_LENGTH: usize = 41;

/// Bits of the header's flags.
pub mod flags {
    pub const LIBRARY: u32 = 0x01;
    pub const REQUIRE_LICENSE_KEY: u32 = 0x02;
    pub const UNATTENDED: u32 = 0x04;
    pub const SINGLE_THREADED: u32 = 0x08;
    pub const RETAINED: u32 = 0x10;
}

const FIELD_REVISION: usize = 0x22;
const FIELD_LANGUAGE_LIBRARY: usize = 0x06;
const FIELD_SECONDARY_LIBRARY: usize = 0x14;
const FIELD_LANGUAGE: usize = 0x24;
const FIELD_SECONDARY_LANGUAGE: usize = 0x28;
const FIELD_SUB_MAIN: u32 = 0x2C;
const FIELD_PROJECT_INFO: u32 = 0x30;
const FIELD_BUILTIN_CONTROLS: usize = 0x34;
const FIELD_FLAGS: usize = 0x3C;
const FIELD_THREADS: usize = 0x40;
const FIELD_MODULE_COUNT: usize = 0x44;
const FIELD_COMPONENT_COUNT: usize = 0x46;
const FIELD_DISPATCH_SLOTS: usize = 0x48;
const FIELD_OBJECT_TABLE: u32 = 0x4C;
const FIELD_COMPONENT_TABLE: u32 = 0x50;
const FIELD_REGISTRATION: u32 = 0x54;
const FIELD_STRINGS: usize = 0x58;

/// The room the registry value for the language library has.
const OVERRIDE_ROOM: usize = 14;

/// The built-in control classes, by their index in the runtime's table.
mod builtin {
    /// Indices that name a class: 0..=24, 37, 38 and 40..=42.
    pub const DEFINED: u64 = 0x1FF_FFFF | 1 << 37 | 1 << 38 | 0b111 << 40;
    /// Classes that are part of every program: 12..=15, 20, 21 and 40..=42.
    pub const ALWAYS: u64 = 0b1111 << 12 | 0b11 << 20 | 0b111 << 40;
    pub const COUNT: u32 = 43;
}

/// The header's mask of built-in control classes: a class below index 43 has
/// its bit set when the class exists and is used by a form or is part of every
/// program. The bits from 43 up are always set.
pub fn builtin_control_mask(used_by_forms: u64) -> u64 {
    (!0 << builtin::COUNT) | (builtin::DEFINED & (used_by_forms | builtin::ALWAYS))
}

/// The languages of the runtime's messages.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Language {
    /// Language library and language identifier of the installed product.
    pub library: Vec<u8>,
    pub id: u32,
    pub secondary_library: Vec<u8>,
    pub secondary_id: u32,
    /// The user's registry value naming another language library, as stored
    /// (terminating NUL included). It counts only when it is at most 14 bytes
    /// and not exactly one byte long.
    pub registry_override: Option<Vec<u8>>,
    /// The language identifier that goes with the registry value.
    pub override_id: u32,
}

/// The names stored behind the header, in the system code page.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Names {
    /// The output file's name without directory and extension.
    pub base_name: Vec<u8>,
    pub title: Vec<u8>,
    pub help_file: Vec<u8>,
    pub project_name: Vec<u8>,
}

/// Where the header's pointers lead.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Tables {
    pub objects: SectionId,
    pub components: SectionId,
    pub registration: SectionId,
    /// The compiler's project information, when it produced any.
    pub project_info: Option<SectionId>,
}

/// Everything the header records.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Header<'a> {
    pub kind: ProjectType,
    pub settings: &'a ProjectSettings,
    pub require_license_key: bool,
    pub language: &'a Language,
    pub names: &'a Names,
    /// The link name of `Sub Main`; empty or absent when the program has none.
    pub sub_main: Option<&'a str>,
    pub used_builtin_controls: u64,
    /// The largest number of dispatch slots a loaded class needs.
    pub dispatch_slots: u16,
    pub module_count: u16,
    pub component_count: u16,
    pub tables: Tables,
}

fn put(header: &mut [u8], at: usize, bytes: &[u8]) {
    let Some(field) = header.get_mut(at..at + bytes.len()) else {
        unimplemented!("a language library name that runs past the header");
    };
    field.copy_from_slice(bytes);
}

fn put_string(header: &mut [u8], at: usize, text: &[u8]) {
    let text = until_nul(text);
    put(header, at, text);
    put(header, at + text.len(), &[0]);
}

fn address(offset: u32, section: SectionId) -> Fixup {
    Fixup { offset, to: Reference::Address(Anchor { section, offset: 0 }) }
}

/// The content of the header's section: the header, then base name, title,
/// help file and project name.
pub fn encode_header(input: &Header<'_>) -> Record {
    let library = matches!(input.kind, ProjectType::OleDll | ProjectType::Control);
    let single_threaded = !is_multithreaded(input.kind, input.settings);
    let bit = |on: bool, value: u32| if on { value } else { 0 };
    let program_flags = bit(library, flags::LIBRARY)
        | bit(input.require_license_key, flags::REQUIRE_LICENSE_KEY)
        | bit(input.settings.unattended, flags::UNATTENDED)
        | bit(single_threaded, flags::SINGLE_THREADED)
        | bit(input.settings.retained, flags::RETAINED);
    let threads = if single_threaded {
        1
    } else if input.settings.thread_per_object {
        u32::MAX
    } else {
        input.settings.max_threads
    };

    // Fields are written in this order: an oversized language name overwrites
    // what precedes it here and is overwritten by what follows.
    let mut header = [0; HEADER_LENGTH];
    put(&mut header, 0, SIGNATURE);
    put(&mut header, FIELD_REVISION, &RUNTIME_REVISION.to_le_bytes());
    put(&mut header, 4, &RUNTIME_BUILD.to_le_bytes());
    put(&mut header, FIELD_FLAGS, &program_flags.to_le_bytes());
    put(&mut header, FIELD_THREADS, &threads.to_le_bytes());
    put(&mut header, FIELD_MODULE_COUNT, &input.module_count.to_le_bytes());
    put(&mut header, FIELD_COMPONENT_COUNT, &input.component_count.to_le_bytes());
    put(&mut header, FIELD_DISPATCH_SLOTS, &input.dispatch_slots.to_le_bytes());
    let mask = builtin_control_mask(input.used_builtin_controls);
    put(&mut header, FIELD_BUILTIN_CONTROLS, &mask.to_le_bytes());

    let language = input.language;
    let override_value =
        language.registry_override.as_deref().filter(|v| v.len() <= OVERRIDE_ROOM && v.len() != 1);
    match override_value {
        Some(value) => {
            put(&mut header, FIELD_LANGUAGE_LIBRARY, value);
            put(&mut header, FIELD_LANGUAGE, &language.override_id.to_le_bytes());
            put_string(&mut header, FIELD_SECONDARY_LIBRARY, b"*");
            put(&mut header, FIELD_SECONDARY_LANGUAGE, &0x409u32.to_le_bytes());
        }
        None => {
            put_string(&mut header, FIELD_LANGUAGE_LIBRARY, &language.library);
            put(&mut header, FIELD_LANGUAGE, &language.id.to_le_bytes());
            put_string(&mut header, FIELD_SECONDARY_LIBRARY, &language.secondary_library);
            put(&mut header, FIELD_SECONDARY_LANGUAGE, &language.secondary_id.to_le_bytes());
        }
    }

    let names = input.names;
    let project_name = until_nul(&names.project_name);
    let project_name = &project_name[..project_name.len().min(PROJECT_NAME_LENGTH)];
    let mut strings = Buffer::default();
    let texts: [&[u8]; 4] = [&names.base_name, &names.title, &names.help_file, project_name];
    for (index, text) in texts.into_iter().enumerate() {
        let offset = HEADER_LENGTH as u32 + strings.offset();
        put(&mut header, FIELD_STRINGS + 4 * index, &offset.to_le_bytes());
        strings.string(text);
    }

    let tables = input.tables;
    let mut fixups = Vec::new();
    if let Some(info) = tables.project_info {
        fixups.push(address(FIELD_PROJECT_INFO, info));
    }
    if let Some(name) = input.sub_main.filter(|name| !name.is_empty()) {
        fixups.push(Fixup { offset: FIELD_SUB_MAIN, to: Reference::Symbol(name.to_string()) });
    }
    fixups.push(address(FIELD_COMPONENT_TABLE, tables.components));
    fixups.push(address(FIELD_OBJECT_TABLE, tables.objects));
    fixups.push(address(FIELD_REGISTRATION, tables.registration));

    let mut bytes = header.to_vec();
    bytes.extend_from_slice(&strings.0);
    Record { bytes, fixups }
}
