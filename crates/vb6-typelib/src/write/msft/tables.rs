//! The tables names, strings, GUIDs and references to other libraries are kept in.

use std::collections::HashMap;

use encoding_rs::Encoding;

use super::{Guid, ImportedKind, ImportedType, InterfaceShape, Kind, MsftError, TypeShape};

/// Fills the unused bytes at the end of a table entry.
pub(super) const PADDING: u8 = 0x57;

const NAME_BUCKETS: usize = 128;
const GUID_BUCKETS: usize = 32;

/// Set for the name of a type.
const NAME_FLAG_TYPE_NAME: u8 = 0x08;
/// Set while one record, enumeration or class is all that uses the name.
const NAME_FLAG_ONE_OWNER: u8 = 0x10;
/// Set for a name of an enumeration member.
const NAME_FLAG_CONSTANT: u8 = 0x20;
const NAME_FLAG_TYPE: u8 = 0x28;
/// The longest name, whose length has ten bits.
const NAME_LIMIT: usize = 0x3ff;

/// `IDispatch` and the OLE automation library that declares it.
const IDISPATCH: Guid = Guid::from_u128(0x00020400_0000_0000_c000_000000000046);
const STDOLE: Guid = Guid::from_u128(0x00020430_0000_0000_c000_000000000046);

pub(super) fn pad(bytes: &mut Vec<u8>) {
    while !bytes.len().is_multiple_of(4) {
        bytes.push(PADDING);
    }
}

pub(super) fn encode(text: &str, code_page: &'static Encoding) -> Result<Vec<u8>, MsftError> {
    let (bytes, _, unmappable) = code_page.encode(text);
    if unmappable {
        return Err(MsftError::Unmappable(text.to_string()));
    }
    Ok(bytes.into_owned())
}

/// The locale names are hashed under when a library declares none.
pub(super) const US_ENGLISH: u32 = 0x409;

/// Refuse the locales whose names are told apart by rules of their own.
pub(super) fn check_locale(locale: u32) {
    // Primary languages with such rules, and Norwegian Nynorsk.
    const OTHER: [u32; 16] = [
        0x01, 0x04, 0x05, 0x08, 0x0a, 0x0d, 0x0e, 0x0f, 0x11, 0x12, 0x15, 0x19, 0x1b, 0x1f, 0x29,
        0x0814,
    ];
    if OTHER.contains(&(locale & 0x3ff)) || OTHER.contains(&(locale & 0xffff)) {
        unimplemented!("tell names apart by the comparison rules of locale {locale:#x}");
    }
}

/// Names, one entry for all the spellings that differ only in case; the first one stays.
pub(super) struct Names {
    code_page: &'static Encoding,
    /// The locale the names are hashed under.
    locale: u32,
    pub data: Vec<u8>,
    pub buckets: [i32; NAME_BUCKETS],
    pub count: usize,
    pub chars: usize,
    /// Entries by stored hash and lower-case spelling.
    by_text: HashMap<(u16, String), i32>,
}

impl Names {
    pub fn new(code_page: &'static Encoding) -> Self {
        Names {
            code_page,
            locale: US_ENGLISH,
            data: Vec::new(),
            buckets: [-1; NAME_BUCKETS],
            count: 0,
            chars: 0,
            by_text: HashMap::new(),
        }
    }

    /// Hash the names under `locale`; 0 stands for US English.
    pub fn set_locale(&mut self, locale: u32) {
        let locale = if locale == 0 { US_ENGLISH } else { locale };
        if locale != self.locale && self.count != 0 {
            unimplemented!("hash the names already stored again under locale {locale:#x}");
        }
        self.locale = locale;
    }

    /// The offset of the entry for `name`, -1 for an empty one. Spellings share an entry when
    /// they differ only in case and have the same hash.
    pub fn add(&mut self, name: &str) -> Result<i32, MsftError> {
        if name.is_empty() {
            return Ok(-1);
        }
        let bytes = encode(name, self.code_page)?;
        if bytes.len() > NAME_LIMIT {
            return Err(MsftError::TooLong(name.to_string()));
        }
        let length = bytes.len() as u16;
        let offset = self.data.len();
        // Only the low word of the hash is stored.
        let hash = crate::name_hash_ansi(&bytes, self.locale) as u16;
        let key = (hash, name.to_lowercase());
        if let Some(&offset) = self.by_text.get(&key) {
            return Ok(offset);
        }
        let bucket = &mut self.buckets[usize::from(hash) % NAME_BUCKETS];
        self.data.extend((-1i32).to_le_bytes());
        self.data.extend(bucket.to_le_bytes());
        *bucket = offset as i32;
        self.data.extend(length.to_le_bytes());
        self.data.extend(hash.to_le_bytes());
        self.data.extend(bytes);
        pad(&mut self.data);
        self.count += 1;
        self.chars += usize::from(length);
        self.by_text.insert(key, offset as i32);
        Ok(offset as i32)
    }

    fn owner(&self, offset: usize) -> i32 {
        let mut owner = [0; 4];
        owner.copy_from_slice(&self.data[offset..offset + 4]);
        i32::from_le_bytes(owner)
    }

    fn set_owner(&mut self, offset: usize, type_index: usize) {
        let hreftype = (type_index * super::TYPEINFO_SIZE) as i32;
        self.data[offset..offset + 4].copy_from_slice(&hreftype.to_le_bytes());
    }

    /// Record that the name is a type's; a name that nothing owns yet becomes its own. Two
    /// types cannot share a name, and an empty name is none.
    pub fn names_type(&mut self, offset: i32, type_index: usize) -> bool {
        let Ok(offset) = usize::try_from(offset) else {
            return true;
        };
        if self.data[offset + 9] & NAME_FLAG_TYPE_NAME != 0 {
            return false;
        }
        let unowned = self.owner(offset) == -1;
        let flags = &mut self.data[offset + 9];
        *flags &= !NAME_FLAG_ONE_OWNER;
        *flags |= NAME_FLAG_TYPE;
        if unowned {
            *flags |= NAME_FLAG_ONE_OWNER;
            self.set_owner(offset, type_index);
        }
        true
    }

    /// Record that the name is a member's.
    pub fn names_member(&mut self, offset: i32, type_index: usize, kind: Kind) {
        let offset = offset as usize;
        let owner = self.owner(offset);
        let flags = &mut self.data[offset + 9];
        if owner == -1 {
            *flags &= !(NAME_FLAG_TYPE_NAME | NAME_FLAG_ONE_OWNER);
            if !matches!(kind, Kind::Interface | Kind::DispatchInterface) {
                *flags |= NAME_FLAG_ONE_OWNER;
            }
        } else if owner != (type_index * super::TYPEINFO_SIZE) as i32 {
            *flags &= !NAME_FLAG_ONE_OWNER;
        }
        if kind == Kind::Enum {
            *flags |= NAME_FLAG_CONSTANT;
        }
        if owner == -1 {
            self.set_owner(offset, type_index);
        }
    }
}

/// Documentation strings and the help file name.
pub(super) struct Strings {
    code_page: &'static Encoding,
    pub data: Vec<u8>,
}

impl Strings {
    pub fn new(code_page: &'static Encoding) -> Self {
        Strings {
            code_page,
            data: Vec::new(),
        }
    }

    /// The offset of the entry for `text`, -1 for an empty one. Only the same bytes share an
    /// entry.
    pub fn add(&mut self, text: &str) -> Result<i32, MsftError> {
        if text.is_empty() {
            return Ok(-1);
        }
        let bytes = encode(text, self.code_page)?;
        let length =
            u16::try_from(bytes.len()).map_err(|_| MsftError::TooLong(text.to_string()))?;
        if let Some(offset) = self.find(&bytes) {
            return Ok(offset as i32);
        }
        let offset = self.data.len();
        self.data.extend(length.to_le_bytes());
        self.data.extend(bytes);
        pad(&mut self.data);
        // No entry is shorter than eight bytes.
        while self.data.len() < offset + 8 {
            self.data.push(PADDING);
        }
        Ok(offset as i32)
    }

    fn find(&self, bytes: &[u8]) -> Option<usize> {
        let mut at: usize = 0;
        loop {
            at = at.next_multiple_of(4);
            let length = self.data.get(at..at + 2)?;
            let length = u16::from_le_bytes([length[0], length[1]]);
            if usize::from(length) == bytes.len()
                && self.data.get(at + 2..at + 2 + bytes.len()) == Some(bytes)
            {
                return Some(at);
            }
            // The step to the next entry is counted in sixteen bits, so it wraps after the
            // longest texts.
            at += usize::from(length.wrapping_add(2).max(8));
        }
    }
}

pub(super) struct Guids {
    pub data: Vec<u8>,
    pub buckets: [i32; GUID_BUCKETS],
    offsets: HashMap<[u8; 16], i32>,
}

impl Guids {
    pub fn new() -> Self {
        Guids {
            data: Vec::new(),
            buckets: [-1; GUID_BUCKETS],
            offsets: HashMap::new(),
        }
    }

    /// The offset of the entry for `guid`. `hreftype` says what it belongs to, -1 for nothing;
    /// a GUID cannot belong to two things.
    pub fn add(&mut self, guid: Guid, hreftype: i32) -> Result<i32, MsftError> {
        if let Some(&offset) = self.offsets.get(&guid.0) {
            if hreftype != -1 {
                let owner = self.owner(offset);
                if owner != [0xff; 4] {
                    return Err(MsftError::DuplicateGuid);
                }
                owner.copy_from_slice(&hreftype.to_le_bytes());
            }
            return Ok(offset);
        }
        let offset = self.data.len() as i32;
        let hash = guid
            .0
            .chunks_exact(2)
            .fold(0, |hash, w| hash ^ u16::from_le_bytes([w[0], w[1]]));
        let bucket = &mut self.buckets[usize::from(hash) % GUID_BUCKETS];
        self.data.extend(guid.0);
        self.data.extend(hreftype.to_le_bytes());
        self.data.extend(bucket.to_le_bytes());
        *bucket = offset;
        self.offsets.insert(guid.0, offset);
        Ok(offset)
    }

    fn owner(&mut self, offset: i32) -> &mut [u8] {
        let at = offset as usize + 16;
        &mut self.data[at..at + 4]
    }

    fn owner_of(&mut self, offset: i32) -> i32 {
        let mut owner = [0; 4];
        owner.copy_from_slice(self.owner(offset));
        i32::from_le_bytes(owner)
    }

    fn set_owner(&mut self, offset: i32, hreftype: i32) {
        self.owner(offset).copy_from_slice(&hreftype.to_le_bytes());
    }

    /// Leave the entry in the table, belonging to nothing.
    pub fn release(&mut self, offset: i32) {
        self.owner(offset).fill(0xff);
    }

    pub fn guid(&self, offset: i32) -> Guid {
        let at = offset as usize;
        let mut guid = [0; 16];
        guid.copy_from_slice(&self.data[at..at + 16]);
        Guid(guid)
    }
}

const IMPORT_SIZE: usize = 12;
const IMPORT_BY_GUID: u32 = 0x1_0000;
/// Added to the offset of a library's entry to say that its GUID entry belongs to it.
const LIBRARY_OWNER: i32 = 2;
/// Set in a reference to a type of another library, and in its GUID entry.
const RECORD_OWNER: i32 = 1;
/// The low bits of an imported library's name length hold the target system, 32-bit Windows.
const SYSTEM_WIN32: u16 = 1;

/// The other libraries and their types this library refers to.
pub(super) struct Imports {
    code_page: &'static Encoding,
    /// One entry per library.
    pub files: Vec<u8>,
    /// One record per type.
    pub records: Vec<u8>,
    /// What each record refers to.
    types: Vec<(ImportedKind, TypeShape)>,
    /// The reference to `IDispatch`, or -1.
    pub dispatch_href: i32,
}

/// The member ids `IDispatch` and, in the first three, `IUnknown` declare.
pub(in crate::write) const DISPATCH_IDS: [i32; 7] = [
    0x6000_0000,
    0x6000_0001,
    0x6000_0002,
    0x6001_0000,
    0x6001_0001,
    0x6001_0002,
    0x6001_0003,
];

/// `IDispatch` as the OLE automation library declares it.
pub(in crate::write) fn dispatch_type() -> ImportedType {
    ImportedType {
        library: STDOLE,
        major: 2,
        minor: 0,
        lcid: 0,
        file: "stdole2.tlb".to_string(),
        type_guid: IDISPATCH,
        kind: ImportedKind::Interface,
        shape: TypeShape {
            index: 4,
            size: 4,
            alignment: 4,
            flags: 0x200,
            interface: Some(InterfaceShape {
                depth: 1,
                inherited: 3,
                functions: 4,
                table_size: 28,
                member_ids: DISPATCH_IDS.to_vec(),
            }),
        },
    }
}

/// The `TKIND_*` of an imported type.
fn type_kind(kind: ImportedKind) -> u8 {
    match kind {
        ImportedKind::Enum => 0,
        ImportedKind::Record => 1,
        ImportedKind::Interface => 3,
        ImportedKind::DispatchInterface => 4,
        ImportedKind::Class => 5,
        ImportedKind::Alias { .. } => 6,
    }
}

impl Imports {
    pub fn new(code_page: &'static Encoding) -> Self {
        Imports {
            code_page,
            files: Vec::new(),
            records: Vec::new(),
            types: Vec::new(),
            dispatch_href: -1,
        }
    }

    /// The first type with the GUID of `IDispatch` is the one the header names.
    pub fn note_dispatch(&mut self, guid: Guid, href: i32) {
        if guid == IDISPATCH && self.dispatch_href == -1 {
            self.dispatch_href = href;
        }
    }

    pub fn count(&self) -> usize {
        self.types.len()
    }

    /// The type a reference made by `refer` names.
    pub fn target(&self, href: i32) -> &(ImportedKind, TypeShape) {
        &self.types[href as usize / IMPORT_SIZE]
    }

    pub fn dispatch(&mut self, guids: &mut Guids) -> Result<i32, MsftError> {
        self.refer(&dispatch_type(), guids)
    }

    /// The entry of the library that declares `ty`: one for each library GUID, which keeps the
    /// version, locale and name it was first seen with.
    fn file(&mut self, ty: &ImportedType, guids: &mut Guids) -> Result<i32, MsftError> {
        let guid = guids.add(ty.library, -1)?;
        let owner = guids.owner_of(guid);
        if owner != -1 {
            // The entry may be this library's own, or a type's.
            return if owner != -2 && owner & LIBRARY_OWNER != 0 {
                Ok(owner & !3)
            } else {
                Err(MsftError::DuplicateGuid)
            };
        }
        // Only the file's own name is stored, not where it was found.
        let name = ty.file.rsplit(['\\', ':']).next().unwrap_or_default();
        let bytes = encode(name, self.code_page)?;
        // The length shares its field with two bits.
        let length = u16::try_from(bytes.len() * 4)
            .map_err(|_| MsftError::TooLong(name.to_string()))?
            | SYSTEM_WIN32;
        let offset = self.files.len() as i32;
        guids.set_owner(guid, offset | LIBRARY_OWNER);
        self.files.extend(guid.to_le_bytes());
        self.files.extend(ty.lcid.to_le_bytes());
        self.files.extend(ty.major.to_le_bytes());
        self.files.extend(ty.minor.to_le_bytes());
        self.files.extend(length.to_le_bytes());
        self.files.extend(bytes);
        pad(&mut self.files);
        Ok(offset)
    }

    /// The reference to a type of another library. A type referred to by its GUID again has the
    /// same reference; one referred to by its position gets a new one each time.
    pub fn refer(&mut self, ty: &ImportedType, guids: &mut Guids) -> Result<i32, MsftError> {
        // References to the first version of the automation library go to the second.
        let replaced;
        let ty = if ty.library == STDOLE && ty.major == 1 && ty.minor == 0 {
            replaced = ImportedType {
                major: 2,
                lcid: 0,
                file: "stdole2.tlb".to_string(),
                ..ty.clone()
            };
            &replaced
        } else {
            ty
        };
        let file = self.file(ty, guids)?;
        // The record names the type by its GUID unless it has none, or the GUID already has an
        // owner here, when it gives the type's position in its library.
        let mut guid = None;
        if ty.type_guid.0 != [0; 16] {
            let offset = guids.add(ty.type_guid, -1)?;
            let owner = guids.owner_of(offset);
            if owner == -1 {
                guid = Some(offset);
            } else if owner != -2 && owner & RECORD_OWNER != 0 {
                let record = (owner & !3) as usize;
                if self.records.get(record + 4..record + 8) == Some(&file.to_le_bytes()) {
                    return Ok(owner);
                }
            }
        }
        // The number of the record is counted in sixteen bits.
        let number = self.types.len() as u16;
        let href = self.records.len() as i32 | RECORD_OWNER;
        let mut flags = u32::from(number) | u32::from(type_kind(ty.kind)) << 24;
        if let Some(offset) = guid {
            flags |= IMPORT_BY_GUID;
            guids.set_owner(offset, href);
        }
        self.records.extend(flags.to_le_bytes());
        self.records.extend(file.to_le_bytes());
        match guid {
            Some(offset) => self.records.extend(offset.to_le_bytes()),
            None => self.records.extend(ty.shape.index.to_le_bytes()),
        }
        self.types.push((ty.kind, ty.shape.clone()));
        self.note_dispatch(ty.type_guid, href);
        Ok(href)
    }
}
