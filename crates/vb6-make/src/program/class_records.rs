//! The classes listed in a program's registration data.

use super::registration::{registration_data, Registration};

const RECORD_LEN: usize = 0x44;
/// Records, strings and tables all start on this boundary.
const ALIGNMENT: usize = 8;
const GUID_LEN: usize = 16;

/// Bits of [`ClassRegistration::flags`].
pub mod class_flags {
    /// The class is listed but cannot be used from outside.
    pub const NOT_PUBLIC: u16 = 0x0001;
    /// Registered with a programmatic identifier and the type library.
    pub const PROGRAMMABLE: u16 = 0x1000;
    pub const CONTROL: u16 = 0x2000;
    pub const DOCUMENT_OBJECT: u16 = 0x8000;
}

/// The licence key of a class that requires one.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct LicenceKey<'a> {
    pub id: [u8; 16],
    pub key: &'a [u8],
}

/// What registering one class needs. Text is in the project's code page and
/// holds no NUL.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ClassRegistration<'a> {
    pub name: &'a [u8],
    pub description: Option<&'a [u8]>,
    /// 0 for a class that cannot be created, otherwise 1 or 2.
    pub creation: u8,
    /// A value of the class that registration does not read.
    pub extra: u32,
    pub class_id: [u8; 16],
    pub interfaces: &'a [[u8; 16]],
    pub source_interfaces: &'a [[u8; 16]],
    /// Recorded for a public control or document object.
    pub misc_status: u32,
    pub flags: u16,
    /// The bitmap resource of a control.
    pub toolbox_bitmap: u16,
    /// The icon resource of a document object.
    pub default_icon: u16,
    pub licence: Option<LicenceKey<'a>>,
}

/// [`registration_data`] followed by the classes, linked from the start of the
/// record in the order given.
pub fn registration_data_with_classes(input: &Registration, classes: &[ClassRegistration]) -> Vec<u8> {
    let mut data = registration_data(input);
    // Where the offset of the next record goes.
    let mut link = 0;
    for class in classes {
        let record = reserve(&mut data, RECORD_LEN);
        put(&mut data, link, &(record as u32).to_le_bytes());
        link = record;
        append_class(&mut data, record, class);
    }
    data
}

fn append_class(data: &mut Vec<u8>, record: usize, class: &ClassRegistration) {
    if let Some(licence) = class.licence {
        let at = reserve(data, GUID_LEN + 4 + licence.key.len());
        put(data, at, &licence.id);
        put(data, at + GUID_LEN, &(licence.key.len() as u32).to_le_bytes());
        put(data, at + GUID_LEN + 4, licence.key);
        put(data, record + 0x3E, &1u16.to_le_bytes());
        put(data, record + 0x40, &(at as u32).to_le_bytes());
    }
    let name = string(data, class.name);
    let interfaces = guids(data, class.interfaces);
    let sources = if class.source_interfaces.is_empty() {
        0
    } else {
        guids(data, class.source_interfaces)
    };
    let description = class.description.map_or(0, |text| string(data, text));

    for (at, value) in [
        (0x04, name),
        (0x08, description),
        (0x0C, u32::from(class.creation)),
        (0x10, class.extra),
        (0x24, class.interfaces.len() as u32),
        (0x28, interfaces),
        (0x2C, sources),
        (0x30, class.source_interfaces.len() as u32),
    ] {
        put(data, record + at, &value.to_le_bytes());
    }
    put(data, record + 0x14, &class.class_id);
    put(data, record + 0x38, &class.flags.to_le_bytes());

    if class.flags & class_flags::NOT_PUBLIC == 0 {
        if class.flags & class_flags::CONTROL != 0 {
            put(data, record + 0x3A, &class.toolbox_bitmap.to_le_bytes());
        }
        if class.flags & (class_flags::CONTROL | class_flags::DOCUMENT_OBJECT) != 0 {
            put(data, record + 0x34, &class.misc_status.to_le_bytes());
        }
    }
    if class.flags & class_flags::DOCUMENT_OBJECT != 0 {
        put(data, record + 0x3C, &class.default_icon.to_le_bytes());
    }
}

/// Makes room for `length` zero bytes on the next boundary.
fn reserve(data: &mut Vec<u8>, length: usize) -> usize {
    let at = data.len().next_multiple_of(ALIGNMENT);
    data.resize(at + length, 0);
    at
}

fn put(data: &mut [u8], at: usize, bytes: &[u8]) {
    data[at..at + bytes.len()].copy_from_slice(bytes);
}

fn string(data: &mut Vec<u8>, text: &[u8]) -> u32 {
    let at = reserve(data, text.len() + 1);
    put(data, at, text);
    at as u32
}

fn guids(data: &mut Vec<u8>, ids: &[[u8; 16]]) -> u32 {
    let at = reserve(data, ids.len() * GUID_LEN);
    put(data, at, ids.as_flattened());
    at as u32
}
