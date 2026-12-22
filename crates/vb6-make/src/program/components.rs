//! The table of classes the program creates through their components: controls
//! of referenced libraries, the project's own controls and designers.

use super::objects::Guid;
use super::record::Buffer;

const HEAD_LENGTH: u32 = 0x38;
const BODY_LENGTH: usize = 0x98;

/// The interfaces a referenced control's class is asked for, in this order;
/// the first one it has decides its [`DataSource`].
pub const DATA_SOURCE_INTERFACES: [Guid; 2] = [
    [0x40, 0x22, 0xB4, 0x1A, 0x70, 0x8C, 0xCE, 0x11, 0x94, 0x21, 0x00, 0xAA, 0x00, 0x62, 0xBE, 0x57],
    [0xB3, 0xFA, 0x0F, 0x7C, 0x84, 0xCD, 0xD0, 0x11, 0x94, 0x9A, 0x00, 0xA0, 0xC9, 0x11, 0x10, 0xED],
];

/// Which of [`DATA_SOURCE_INTERFACES`] a class has.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DataSource {
    First,
    Second,
}

impl DataSource {
    fn bit(self) -> u16 {
        match self {
            DataSource::First => 0x1,
            DataSource::Second => 0x8,
        }
    }
}

/// How a referenced control's class is licensed.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Licensing {
    /// An OLE 1 class: it is recorded by its class string and has no key.
    Ole1 { class_string: Vec<u8> },
    /// The run-time licence key, if the class factory gives one.
    Key(Option<Vec<u8>>),
}

/// The names of one procedure and its parameters.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ProcedureNames {
    pub member_id: u32,
    /// The procedure's name, then its parameters' names.
    pub names: Vec<String>,
}

/// Where a class comes from.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ClassOrigin {
    Referenced {
        /// The file that serves the class.
        server_file: Vec<u8>,
        licensing: Licensing,
        data_source: Option<DataSource>,
    },
    /// A control of this project.
    OwnControl { licence_key: Option<Vec<u8>>, visibility: Visibility },
    Designer {
        /// The registered in-process server of the class.
        server_file: Vec<u8>,
        licence_key: Option<Vec<u8>>,
    },
}

/// Whether one of the project's controls is public.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Visibility {
    Public,
    /// A private control records its parameter names, unless unused control
    /// information is removed. `None` when it has no type information.
    Private(Option<Vec<ProcedureNames>>),
}

/// An event of a class.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Event {
    pub dispatch_id: u32,
    pub flags: u32,
    pub values: [u32; 2],
    pub last_value: u32,
    pub name: Vec<u8>,
}

/// A class the runtime may have to create.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ComponentClass {
    /// A form uses it, or it is marked as part of every program.
    pub used: bool,
    /// The class needs a record at run time; other classes are left out.
    pub has_runtime_record: bool,
    pub origin: ClassOrigin,
    pub class_id: Guid,
    /// The class description's further identifiers, stored at body offsets
    /// 0x10, 0x20, 0x30, 0x40, 0x60 and 0x70.
    pub identifiers: [Guid; 6],
    /// Stored at body offsets 0x50 to 0x5C.
    pub values: [u32; 4],
    /// Stored at body offsets 0x84 and 0x88.
    pub flags: [u32; 2],
    /// Stored at body offset 0x8C, together with the data source bit.
    pub status: u16,
    /// Stored at body offset 0x8E.
    pub status_2: u16,
    pub events: Option<Vec<Event>>,
    /// Data blocks of the class, copied as they are; record head offsets 0x08,
    /// 0x0C, 0x10 and 0x14.
    pub blocks: [Option<Vec<u8>>; 4],
    /// `Library.Class`, the name the runtime looks the class up by.
    pub qualified_name: Vec<u8>,
    /// The class name alone.
    pub short_name: Vec<u8>,
}

/// The names of a control's procedures: per procedure a twelve byte head
/// (member, name count, size) and the names in UTF-16, then an empty head.
pub fn parameter_names(procedures: &[ProcedureNames]) -> Vec<u8> {
    let mut out = Buffer::default();
    for procedure in procedures {
        let mut names = Buffer::default();
        for name in &procedure.names {
            for unit in name.encode_utf16().chain([0]) {
                names.word(unit);
            }
        }
        out.dword(procedure.member_id);
        out.dword(procedure.names.len() as u32);
        out.dword(12 + names.offset());
        out.put(&names.0);
    }
    out.put(&[0; 12]);
    out.0
}

/// One record: a head of offsets (relative to the record; zero for what is
/// absent), the body, then the data the head points at. Records end on an
/// eight byte boundary.
pub fn component_record(class: &ComponentClass, remove_unused_info: bool) -> Vec<u8> {
    let (server_file, ole1, licence_key, data_source, names): (&[u8], _, _, _, _) = match &class.origin {
        ClassOrigin::Referenced { server_file, licensing, data_source } => match licensing {
            Licensing::Ole1 { class_string } => (server_file, Some(class_string), None, *data_source, None),
            Licensing::Key(key) => (server_file, None, key.as_ref(), *data_source, None),
        },
        ClassOrigin::OwnControl { licence_key, visibility } => {
            let names = match visibility {
                Visibility::Private(procedures) if !remove_unused_info => Some(procedures),
                _ => None,
            };
            (b"", None, licence_key.as_ref(), None, names)
        }
        ClassOrigin::Designer { server_file, licence_key } => {
            (server_file, None, licence_key.as_ref(), None, None)
        }
    };

    let mut head = [0u32; HEAD_LENGTH as usize / 4];
    let mut record = Buffer(vec![0; HEAD_LENGTH as usize]);
    record.align();
    head[1] = record.offset();

    let body_start = record.0.len();
    record.put(&class.class_id);
    for identifier in &class.identifiers[..4] {
        record.put(identifier);
    }
    for value in class.values {
        record.dword(value);
    }
    for identifier in &class.identifiers[4..] {
        record.put(identifier);
    }
    record.dword(0);
    record.dword(class.flags[0]);
    record.dword(class.flags[1]);
    record.word(class.status | data_source.map_or(0, DataSource::bit));
    record.word(class.status_2);
    record.word(0);
    record.word(class.events.as_ref().map_or(0, |events| events.len() as u16));
    record.dword(u32::from(ole1.is_some()));
    debug_assert_eq!(record.0.len() - body_start, BODY_LENGTH);
    record.align();

    for (slot, block) in head[2..6].iter_mut().zip(&class.blocks) {
        if let Some(block) = block {
            *slot = record.offset();
            record.put(block);
            record.align();
        }
    }
    if let Some(events) = &class.events {
        head[6] = record.offset();
        for event in events {
            record.dword(event.dispatch_id);
            record.dword(event.flags);
            record.dword(event.values[0]);
            record.dword(event.values[1]);
            // The name pointer, which the runtime sets when it reads the names.
            record.dword(0);
            record.dword(event.last_value);
        }
        for event in events {
            record.string(&event.name);
        }
    }
    if let Some(key) = licence_key {
        head[7] = record.offset();
        // An empty key is told apart from no key.
        head[8] = match key.len() {
            0 => u32::MAX,
            length => length as u32,
        };
        record.put(key);
    }
    if let Some(class_string) = ole1 {
        head[9] = record.offset();
        record.string(class_string);
    }
    head[10] = record.offset();
    record.string(server_file);
    head[11] = record.offset();
    record.string(&class.qualified_name);
    head[12] = record.offset();
    record.string(&class.short_name);
    if let Some(procedures) = names {
        head[13] = record.offset();
        if let Some(procedures) = procedures {
            record.put(&parameter_names(procedures));
        }
    }
    record.align();
    head[0] = record.offset();

    for (field, value) in record.0.chunks_exact_mut(4).zip(head) {
        field.copy_from_slice(&value.to_le_bytes());
    }
    record.0
}

/// The content of the component table and the number of records in it.
pub fn component_table(classes: &[ComponentClass], remove_unused_info: bool) -> (Vec<u8>, u16) {
    let mut table = Vec::new();
    let mut count: u16 = 0;
    let recorded =
        classes.iter().filter(|class| class.has_runtime_record && (class.used || !remove_unused_info));
    for class in recorded {
        table.extend(component_record(class, remove_unused_info));
        count = count.wrapping_add(1);
    }
    (table, count)
}
