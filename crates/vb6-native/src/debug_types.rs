//! Type records of the debug file, in the CodeView record layout.

use std::collections::HashMap;

use crate::tree::{Class, Member, TypeDef, TypeId};

const POINTER: u16 = 0x1002;
const ARRAY: u16 = 0x1003;
const STRUCTURE: u16 = 0x1005;
const ENUM: u16 = 0x1007;
const FIELD_LIST: u16 = 0x1203;
const ENUMERATE: u16 = 0x0403;
const INDEX: u16 = 0x1404;
const DATA_MEMBER: u16 = 0x1405;

/// Records are assembled in a buffer of this size.
const BUFFER: usize = 0x400;

const T_LONG: u32 = 0x12;
const T_BOOL_UNDERLYING: u32 = 0x11;

/// The primitive type numbers by class; `None` marks classes with no
/// primitive form.
fn primitive(class: Class) -> Option<u32> {
    Some(match class.0 {
        2 => 3,
        4 => 0x10,
        5 => 0x20,
        6 => 0x11,
        7 => 0x21,
        8 => 0x12,
        9 => 0x22,
        10 => 0x40,
        11 | 12 => 0x41,
        13 => 0x13,
        16 => 0x471,
        19 => 3,
        _ => return None,
    })
}

struct Record {
    bytes: Vec<u8>,
    index: u32,
}

impl Record {
    fn u8(&mut self, value: u8) {
        self.bytes.push(value);
    }

    fn u16(&mut self, value: u16) {
        self.bytes.extend_from_slice(&value.to_le_bytes());
    }

    fn u32(&mut self, value: u32) {
        self.bytes.extend_from_slice(&value.to_le_bytes());
    }

    /// The numeric leaf form.
    fn numeric(&mut self, value: i32) {
        if (0..0x8000).contains(&value) {
            self.u16(value as u16);
        } else if (-0x7fff..0).contains(&value) {
            self.u16(0x8001);
            self.u16(value as u16);
        } else {
            self.u16(0x8003);
            self.u32(value as u32);
        }
    }

    fn name(&mut self, name: &[u8]) {
        self.u8(name.len() as u8);
        self.bytes.extend_from_slice(name);
    }

    fn align(&mut self) {
        let rest = self.bytes.len() % 4;
        if rest != 0 {
            for left in (1..=4 - rest).rev() {
                self.u8(0xf0 + left as u8);
            }
        }
    }

    /// Room for a dword filled in once the record is committed.
    fn placeholder(&mut self) -> usize {
        let at = self.bytes.len();
        self.u32(0);
        at
    }
}

/// The type records of one module.
pub(crate) struct DebugTypes {
    records: Vec<Vec<u8>>,
    next: u32,
    known: HashMap<TypeId, u32>,
    boolean: Option<u32>,
    variant: Option<u32>,
}

impl DebugTypes {
    pub(crate) fn new() -> Self {
        DebugTypes {
            records: Vec::new(),
            next: 0x1000,
            known: HashMap::new(),
            boolean: None,
            variant: None,
        }
    }

    /// The committed records, each starting with its length word.
    pub(crate) fn records(&self) -> &[Vec<u8>] {
        &self.records
    }

    fn start(&mut self, leaf: u16) -> Record {
        let mut record = Record {
            bytes: vec![0, 0],
            index: self.next,
        };
        self.next += 1;
        record.u16(leaf);
        record
    }

    /// Returns the record's position for later patching.
    fn commit(&mut self, mut record: Record) -> usize {
        record.align();
        let length = record.bytes.len() as u16 - 2;
        record.bytes[..2].copy_from_slice(&length.to_le_bytes());
        self.records.push(record.bytes);
        self.records.len() - 1
    }

    fn patch(&mut self, record: usize, at: usize, value: u32) {
        self.records[record][at..at + 4].copy_from_slice(&value.to_le_bytes());
    }

    /// Starts an entry of a field list, continuing the list in a new record
    /// when the buffer is nearly full.
    fn entry(&mut self, list: &mut Record, leaf: u16, required: usize) {
        list.align();
        if BUFFER - list.bytes.len() < required + 0x10 {
            list.u16(INDEX);
            list.u16(0);
            list.u32(self.next);
            let full = std::mem::replace(list, self.start(FIELD_LIST));
            self.commit(full);
        }
        list.u16(leaf);
    }

    fn enumerator(&mut self, list: &mut Record, name: &[u8], value: i32) {
        self.entry(list, ENUMERATE, name.len() + 0x10);
        list.u16(3);
        list.numeric(value);
        list.name(name);
    }

    fn data_member(&mut self, list: &mut Record, access: u16, ty: u32, offset: i32, name: &[u8]) {
        self.entry(list, DATA_MEMBER, name.len() + 0x14);
        list.u16(access);
        list.u32(ty);
        list.numeric(offset);
        list.name(name);
    }

    /// The type number of `id`, writing whatever records it still needs.
    pub(crate) fn index(&mut self, types: &[TypeDef], id: TypeId) -> u32 {
        if let Some(&index) = self.known.get(&id) {
            return index;
        }
        match &types[id.0] {
            TypeDef::Scalar(class) => {
                let index = match *class {
                    Class::BOOLEAN => self.boolean_type(),
                    Class::VARIANT => self.variant_type(),
                    other => match primitive(other) {
                        Some(index) => index,
                        None => return 0,
                    },
                };
                self.known.insert(id, index);
            }
            TypeDef::FixedString { length } => {
                let mut record = self.start(ARRAY);
                self.known.insert(id, record.index);
                record.u32(0x71);
                record.u32(T_LONG);
                record.numeric((length << 1) as i32);
                record.u8(0);
                self.commit(record);
            }
            TypeDef::FixedArray {
                element,
                element_size,
                counts,
            } => {
                let mut index = self.index(types, *element);
                let mut size = *element_size;
                for count in counts.iter().rev() {
                    size = size.wrapping_mul(*count);
                    let mut record = self.start(ARRAY);
                    record.u32(index);
                    record.u32(T_LONG);
                    record.numeric(size as i32);
                    record.u8(0);
                    index = record.index;
                    self.commit(record);
                }
                self.known.insert(id, index);
            }
            TypeDef::ArrayDescriptor { element, rank } => {
                let index = self.descriptor(types, *element, *rank);
                self.known.insert(id, index);
            }
            TypeDef::ArrayPointer { element } => {
                let (record, at) = self.pointer(id, 10);
                let index = self.descriptor(types, *element, 0);
                self.patch(record, at, index);
            }
            TypeDef::Pointer {
                target,
                target_class,
                marked,
            } => {
                let plain = target_class.0 < 0x12
                    || (target_class.0 > 0x14 && *target_class != Class::ENUM);
                if !marked && plain {
                    let index = self.index(types, *target);
                    if index < 0x100 {
                        self.known.insert(id, index | 0x400);
                        return index | 0x400;
                    }
                }
                let (record, at) = self.pointer(id, if *marked { 0x2a } else { 10 });
                let index = self.index(types, *target);
                self.patch(record, at, index);
            }
            TypeDef::Record {
                name,
                size,
                members,
            } => {
                self.record(types, Some(id), name, *size, members);
            }
            TypeDef::Enumeration { name, members } => {
                let mut record = self.start(ENUM);
                self.known.insert(id, record.index);
                let count_at = record.placeholder();
                record.u32(T_LONG);
                let list_at = record.placeholder();
                record.name(name);
                let record = self.commit(record);
                let mut list = self.start(FIELD_LIST);
                let list_index = list.index;
                for (name, value) in members {
                    self.enumerator(&mut list, name, *value);
                }
                self.commit(list);
                self.patch(record, count_at, members.len() as u32);
                self.patch(record, list_at, list_index);
            }
        }
        self.known[&id]
    }

    /// A pointer record whose target is filled in afterwards.
    fn pointer(&mut self, id: TypeId, attributes: u32) -> (usize, usize) {
        let mut record = self.start(POINTER);
        self.known.insert(id, record.index);
        let at = record.placeholder();
        record.u32(attributes);
        (self.commit(record), at)
    }

    /// A structure record for a record type. Without `id` it is written anew
    /// on every request.
    pub(crate) fn record(
        &mut self,
        types: &[TypeDef],
        id: Option<TypeId>,
        name: &[u8],
        size: u32,
        members: &[Member],
    ) -> u32 {
        let mut record = self.start(STRUCTURE);
        let index = record.index;
        if let Some(id) = id {
            self.known.insert(id, index);
        }
        let count_at = record.placeholder();
        let list_at = record.placeholder();
        record.u32(0);
        record.u32(0);
        record.numeric(size as i32);
        record.name(name);
        let record = self.commit(record);
        for member in members {
            self.index(types, member.debug_type);
        }
        let mut list = self.start(FIELD_LIST);
        let list_index = list.index;
        for member in members {
            let ty = self.index(types, member.debug_type);
            let access = if member.shared { 1 } else { 3 };
            self.data_member(&mut list, access, ty, member.offset, &member.name);
        }
        self.commit(list);
        self.patch(record, count_at, members.len() as u32);
        self.patch(record, list_at, list_index);
        index
    }

    /// Pointer to the element, the structure and its fields. Returns the
    /// structure's type number.
    fn descriptor(&mut self, types: &[TypeDef], element: TypeId, rank: u32) -> u32 {
        let rank = if rank == 0 { 3 } else { rank };
        let mut data = self.start(POINTER);
        let data_index = data.index;
        let target_at = data.placeholder();
        data.u32(10);
        let data = self.commit(data);
        let target = self.index(types, element);
        self.patch(data, target_at, target);

        let mut record = self.start(STRUCTURE);
        let index = record.index;
        let count_at = record.placeholder();
        let list_at = record.placeholder();
        record.u32(0);
        record.u32(0);
        record.numeric((rank * 8 + 0x18) as i32);
        record.name(b"SAFEARRAY");
        let record = self.commit(record);

        let mut list = self.start(FIELD_LIST);
        let list_index = list.index;
        self.data_member(&mut list, 3, 0x21, 0, b"Dimensions");
        self.data_member(&mut list, 3, data_index, 0xc, b"Data");
        for dimension in 1..=rank {
            let at = 0x10 + 8 * (dimension as i32 - 1);
            let size = format!("Size{dimension}");
            self.data_member(&mut list, 3, 0x22, at, size.as_bytes());
            let bound = format!("LBound{dimension}");
            self.data_member(&mut list, 3, T_LONG, at + 4, bound.as_bytes());
        }
        self.commit(list);
        self.patch(record, count_at, 2 + 2 * rank);
        self.patch(record, list_at, list_index);
        index
    }

    /// An enumeration the debugger needs that no source declares.
    fn built_in_enum(&mut self, name: &[u8], values: &[(&str, i32)]) -> u32 {
        let mut record = self.start(ENUM);
        let index = record.index;
        let count_at = record.placeholder();
        record.u32(T_BOOL_UNDERLYING);
        let list_at = record.placeholder();
        record.name(name);
        let record = self.commit(record);
        let mut list = self.start(FIELD_LIST);
        let list_index = list.index;
        for (name, value) in values {
            self.enumerator(&mut list, name.as_bytes(), *value);
        }
        self.commit(list);
        self.patch(record, count_at, values.len() as u32);
        self.patch(record, list_at, list_index);
        index
    }

    fn boolean_type(&mut self) -> u32 {
        if let Some(index) = self.boolean {
            return index;
        }
        let index = self.built_in_enum(b"Boolean", &[("False", 0), ("True", -1)]);
        self.boolean = Some(index);
        index
    }

    fn variant_type(&mut self) -> u32 {
        if let Some(index) = self.variant {
            return index;
        }
        let boolean = self.boolean_type();
        let tags = self.built_in_enum(
            b"VARENUM",
            &[
                ("Empty", 0),
                ("Null", 1),
                ("Integer", 2),
                ("Long", 3),
                ("Single", 4),
                ("Double", 5),
                ("Currency", 6),
                ("Date", 7),
                ("String", 8),
                ("Object", 9),
                ("Error", 10),
                ("Boolean", 11),
                ("UnkObject", 13),
                ("Decimal", 14),
                ("Byte", 17),
                ("Integer Array", 0x2002),
                ("Long Array", 0x2003),
                ("Single Array", 0x2004),
                ("Double Array", 0x2005),
                ("Currency Array", 0x2006),
                ("Date Array", 0x2007),
                ("String Array", 0x2008),
                ("Object Array", 0x2009),
                ("Error Array", 0x200a),
                ("Boolean Array", 0x200b),
                ("Variant Array", 0x200c),
                ("UnkObject Array", 0x200d),
            ],
        );
        let mut record = self.start(STRUCTURE);
        let index = record.index;
        let count_at = record.placeholder();
        let list_at = record.placeholder();
        record.u32(0);
        record.u32(0);
        record.numeric(0x10);
        record.name(b"Variant");
        let record = self.commit(record);
        let mut list = self.start(FIELD_LIST);
        let list_index = list.index;
        self.data_member(&mut list, 3, tags, 0, b"VarType");
        let fields: [(&str, u32); 6] = [
            ("IntegerValue", 0x11),
            ("LongValue", 0x12),
            ("SingleValue", 0x40),
            ("DoubleValue", 0x41),
            ("BooleanValue", boolean),
            ("StringValue", 0x471),
        ];
        for (name, ty) in fields {
            self.data_member(&mut list, 3, ty, 8, name.as_bytes());
        }
        self.commit(list);
        self.patch(record, count_at, 7);
        self.patch(record, list_at, list_index);
        self.variant = Some(index);
        index
    }
}
