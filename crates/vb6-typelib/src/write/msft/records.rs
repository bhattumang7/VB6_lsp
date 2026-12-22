//! Type descriptors, stored values and the records of one type's members.

use std::collections::HashMap;

use encoding_rs::Encoding;

use super::tables::{encode, pad, Guids};
use super::{Desc, Func, Guid, MsftError, Type, Value, VarBody};

pub(super) const VT_EMPTY: u16 = 0;
pub(super) const VT_NULL: u16 = 1;
pub(super) const VT_I2: u16 = 2;
pub(super) const VT_I4: u16 = 3;
pub(super) const VT_R4: u16 = 4;
pub(super) const VT_R8: u16 = 5;
pub(super) const VT_CY: u16 = 6;
pub(super) const VT_DATE: u16 = 7;
pub(super) const VT_DECIMAL: u16 = 14;
pub(super) const VT_FILETIME: u16 = 64;
pub(super) const VT_BSTR: u16 = 8;
pub(super) const VT_DISPATCH: u16 = 9;
pub(super) const VT_ERROR: u16 = 10;
pub(super) const VT_BOOL: u16 = 11;
pub(super) const VT_VARIANT: u16 = 12;
pub(super) const VT_UNKNOWN: u16 = 13;
pub(super) const VT_I1: u16 = 16;
pub(super) const VT_UI1: u16 = 17;
pub(super) const VT_UI2: u16 = 18;
pub(super) const VT_UI4: u16 = 19;
pub(super) const VT_I8: u16 = 20;
pub(super) const VT_UI8: u16 = 21;
pub(super) const VT_INT: u16 = 22;
pub(super) const VT_UINT: u16 = 23;
const VT_VOID: u16 = 24;
pub(super) const VT_HRESULT: u16 = 25;
const VT_PTR: u16 = 26;
const VT_SAFEARRAY: u16 = 27;
const VT_CARRAY: u16 = 28;
const VT_USERDEFINED: u16 = 29;
pub(super) const VT_LPSTR: u16 = 30;
pub(super) const VT_LPWSTR: u16 = 31;
pub(super) const VT_BYREF: u16 = 0x4000;
/// The second word of a descriptor whose target is itself a descriptor or a named type.
pub(super) const MIX_COMPOSITE: u16 = 0x7fff;
pub(super) const MIX_CARRAY: u16 = 0x7ffe;

const VAR_PERINSTANCE: u16 = 0;
const VAR_CONST: u16 = 2;
/// The largest bit pattern a value packed into its own field can have.
const INLINE_LIMIT: u32 = 0x3ff_ffff;

/// Sizes of the structures a reader rebuilds from a record, in a 32-bit process.
pub(super) const FUNCDESC_SIZE: usize = 52;
pub(super) const VARDESC_SIZE: usize = 36;
pub(super) const ELEMDESC_SIZE: usize = 16;
const TYPEDESC_SIZE: usize = 8;
pub(super) const PARAMDESCEX_SIZE: usize = 24;
pub(super) const VARIANT_SIZE: usize = 16;

/// The segments that hold what type fields and value fields point at.
#[derive(Default)]
pub(super) struct Data {
    pub descriptors: Vec<u8>,
    pub arrays: Vec<u8>,
    pub values: Vec<u8>,
    /// The custom data entries of the library, its types and their members.
    pub custom: Vec<u8>,
    known: HashMap<[u8; 8], i32>,
    /// Where each stored value is, by its bytes without padding.
    stored: HashMap<Vec<u8>, i32>,
}

/// A type as it is stored.
pub(super) struct Encoded {
    /// The type field.
    pub field: i32,
    /// The plain type a value of it is converted to.
    pub mix: u16,
    /// The second word a descriptor pointing at it takes.
    target_mix: u16,
    /// How many bytes a reader needs beyond the field itself.
    pub extra: usize,
}

fn add_descriptor(entry: [u8; 8], data: &mut Data) -> i32 {
    let next = data.descriptors.len() as i32;
    let offset = *data.known.entry(entry).or_insert(next);
    if offset == next {
        data.descriptors.extend(entry);
    }
    offset
}

/// Store what the type field of `desc` points at, and return the field.
pub(super) fn descriptor(desc: &Desc, data: &mut Data) -> Result<Encoded, MsftError> {
    let (vt, mix, target, target_mix, extra) = match desc {
        Desc::Simple(vt) => {
            let mix = match *vt {
                VT_INT => VT_I4,
                VT_UINT => VT_UI4,
                VT_VOID => VT_EMPTY,
                VT_LPSTR | VT_LPWSTR => MIX_CARRAY,
                0..=14 | 16..=21 | VT_HRESULT => *vt,
                other => return Err(MsftError::BadType(other)),
            };
            let field = 0x8000_0000 | u32::from(mix) << 16 | u32::from(*vt);
            return Ok(Encoded {
                field: field as i32,
                mix,
                target_mix: mix,
                extra: 0,
            });
        }
        Desc::Pointer(inner) | Desc::SafeArray(inner) => {
            let vt = if matches!(desc, Desc::Pointer(_)) {
                VT_PTR
            } else {
                VT_SAFEARRAY
            };
            let inner = descriptor(inner, data)?;
            (
                vt,
                inner.target_mix | VT_BYREF,
                inner.field,
                MIX_COMPOSITE,
                inner.extra + TYPEDESC_SIZE,
            )
        }
        Desc::FixedArray(element, bounds) => {
            let too_long = || MsftError::TooLong(format!("{} dimensions", bounds.len()));
            let dimensions = u16::try_from(bounds.len()).map_err(|_| too_long())?;
            let bound_bytes = dimensions.checked_mul(8).ok_or_else(too_long)?;
            // The array's place comes before whatever its element needs.
            let offset = data.arrays.len();
            data.arrays.resize(offset + 8 + usize::from(bound_bytes), 0);
            let element = descriptor(element, data)?;
            let mut array = Vec::new();
            array.extend(element.field.to_le_bytes());
            array.extend(dimensions.to_le_bytes());
            array.extend(bound_bytes.to_le_bytes());
            for (elements, lower) in bounds {
                array.extend(elements.to_le_bytes());
                array.extend(lower.to_le_bytes());
            }
            data.arrays[offset..offset + array.len()].copy_from_slice(&array);
            // The element's type, the dimension count and the bounds.
            let extra = element.extra + TYPEDESC_SIZE + 4 + usize::from(bound_bytes);
            (VT_CARRAY, MIX_CARRAY, offset as i32, MIX_CARRAY, extra)
        }
        Desc::Named { href, enumeration } => {
            let mix = if *enumeration { VT_I4 } else { MIX_COMPOSITE };
            (VT_USERDEFINED, mix, *href, mix, 0)
        }
    };
    let mut entry = [0; 8];
    entry[..2].copy_from_slice(&vt.to_le_bytes());
    entry[2..4].copy_from_slice(&mix.to_le_bytes());
    entry[4..].copy_from_slice(&target.to_le_bytes());
    Ok(Encoded {
        field: add_descriptor(entry, data),
        mix,
        target_mix,
        extra,
    })
}

/// A value as it is stored, which can be more than a caller can give.
pub(super) enum Stored {
    Value(Value),
    NullString,
}

/// The value field for `value`: the value itself when it fits 26 bits, else the offset where
/// it is stored. Equal stored values share one entry.
pub(super) fn value_field(
    value: &Stored,
    type_index: usize,
    code_page: &'static Encoding,
    data: &mut Data,
) -> Result<i32, MsftError> {
    let inline = |vt: u16, bits: u32| Ok((0x8000_0000 | u32::from(vt) << 26 | bits) as i32);
    let small = |bits: u32| bits <= INLINE_LIMIT;
    let value = match value {
        Stored::Value(value) => value,
        // A string that is not there has the length -1.
        Stored::NullString => return Ok(shared(VT_BSTR, &(-1i32).to_le_bytes(), data)),
    };
    let (vt, payload) = match value {
        Value::Empty => return Err(MsftError::BadType(VT_EMPTY)),
        Value::Null => return Err(MsftError::BadType(VT_NULL)),
        Value::Date(days) => (VT_DATE, days.to_le_bytes().to_vec()),
        Value::Decimal(_) => unimplemented!("store a decimal default in a type library"),
        Value::FileTime(_) => unimplemented!("store a file time default in a type library"),
        Value::Integer(vt, number) => match *vt {
            VT_I2 | VT_UI2 | VT_BOOL => return inline(*vt, u32::from(*number as u16)),
            VT_I1 | VT_UI1 => return inline(*vt, u32::from(*number as u8)),
            VT_I4 | VT_UI4 | VT_INT | VT_UINT | VT_ERROR => {
                let bits = *number as u32;
                if small(bits) {
                    return inline(*vt, bits);
                }
                (*vt, bits.to_le_bytes().to_vec())
            }
            // An object value can only be `Nothing`.
            VT_DISPATCH | VT_UNKNOWN => {
                return match *number {
                    0 => inline(*vt, 0),
                    _ => Err(MsftError::TypeMismatch(type_index)),
                }
            }
            // The number is the value's eight bytes: ten-thousandths for a `Currency`.
            VT_CY | VT_I8 | VT_UI8 => (*vt, number.to_le_bytes().to_vec()),
            other => return Err(MsftError::BadType(other)),
        },
        Value::Single(number) => {
            let bits = number.to_bits();
            if small(bits) {
                return inline(VT_R4, bits);
            }
            (VT_R4, bits.to_le_bytes().to_vec())
        }
        Value::Double(number) => (VT_R8, number.to_le_bytes().to_vec()),
        Value::String(text) => {
            let bytes = encode(text, code_page)?;
            let length =
                i32::try_from(bytes.len()).map_err(|_| MsftError::TooLong(text.clone()))?;
            let mut payload = length.to_le_bytes().to_vec();
            payload.extend(bytes);
            (VT_BSTR, payload)
        }
    };
    Ok(shared(vt, &payload, data))
}

/// Where the value of type `vt` with these bytes is stored, adding it if it is new.
fn shared(vt: u16, payload: &[u8], data: &mut Data) -> i32 {
    let mut entry = vt.to_le_bytes().to_vec();
    entry.extend(payload);
    if let Some(&offset) = data.stored.get(&entry) {
        return offset;
    }
    let offset = data.values.len() as i32;
    data.values.extend(&entry);
    pad(&mut data.values);
    data.stored.insert(entry, offset);
    offset
}

fn size_field(size: usize) -> Result<u16, MsftError> {
    u16::try_from(size)
        .map_err(|_| MsftError::TooLong(format!("a member description of {size} bytes")))
}

/// The help context and documentation string a record ends its fixed part with, as far as
/// either is set.
fn help_attributes(help_context: u32, doc: i32) -> Vec<i32> {
    if doc != -1 {
        vec![help_context as i32, doc]
    } else if help_context != 0 {
        vec![help_context as i32]
    } else {
        Vec::new()
    }
}

struct Record {
    bytes: Vec<u8>,
}

impl Record {
    /// A record whose first field, its size and position, is filled in by `finish`.
    fn new() -> Self {
        Record { bytes: vec![0; 4] }
    }

    fn int(&mut self, value: i32) {
        self.bytes.extend(value.to_le_bytes());
    }

    fn words(&mut self, low: u16, high: u16) {
        self.bytes.extend(low.to_le_bytes());
        self.bytes.extend(high.to_le_bytes());
    }

    fn finish(mut self, index: usize) -> Result<Vec<u8>, MsftError> {
        let size = size_field(self.bytes.len())?;
        let index = size_field(index)?;
        self.bytes[..2].copy_from_slice(&size.to_le_bytes());
        self.bytes[2..4].copy_from_slice(&index.to_le_bytes());
        Ok(self.bytes)
    }
}

fn function_record(func: &Func, index: usize) -> Result<Vec<u8>, MsftError> {
    let mut record = Record::new();
    record.int(func.result);
    record.int(i32::from(func.flags));
    record.words(func.vtable_field, size_field(func.needed)?);
    record.words(func.kinds, func.next);
    record.words(func.params.len() as u16, func.optional_params as u16);
    for attribute in help_attributes(func.help_context, func.doc) {
        record.int(attribute);
    }
    if func.params.iter().any(|p| p.default.is_some()) {
        for param in &func.params {
            record.int(param.default.unwrap_or(-1));
        }
    }
    for param in &func.params {
        record.int(param.ty);
        record.int(param.name);
        record.int(i32::from(param.flags));
    }
    record.finish(index)
}

/// The block of member records of a type: their total size, the records, then the member ids,
/// name offsets and record offsets of the functions and variables. Empty for a type without
/// members.
pub(super) fn member_block(ty: &Type, field_offsets: &[u32]) -> Result<Vec<u8>, MsftError> {
    if ty.funcs.is_empty() && ty.vars.is_empty() {
        return Ok(Vec::new());
    }
    let mut records = Vec::new();
    for (index, func) in ty.funcs.iter().enumerate() {
        records.push(function_record(func, index)?);
    }
    for (index, var) in ty.vars.iter().enumerate() {
        let (kind, value) = match var.body {
            VarBody::Constant => (VAR_CONST, var.value),
            VarBody::Field(_) => (VAR_PERINSTANCE, field_offsets[index] as i32),
        };
        let mut record = Record::new();
        record.int(var.ty);
        record.int(0);
        record.words(kind, size_field(var.needed)?);
        record.int(value);
        // A variable has no help context of its own, only the field for one.
        for attribute in help_attributes(0, var.doc) {
            record.int(attribute);
        }
        records.push(record.finish(index)?);
    }

    let mut block = Vec::new();
    let total: usize = records.iter().map(Vec::len).sum();
    block.extend((total as u32).to_le_bytes());
    for record in &records {
        block.extend(record);
    }
    for id in ty
        .funcs
        .iter()
        .map(|f| f.id)
        .chain(ty.vars.iter().map(|v| v.id))
    {
        block.extend(id.to_le_bytes());
    }
    for name in ty
        .funcs
        .iter()
        .map(|f| f.name)
        .chain(ty.vars.iter().map(|v| v.name))
    {
        block.extend(name.to_le_bytes());
    }
    let mut offset = 0u32;
    for record in &records {
        block.extend(offset.to_le_bytes());
        offset += record.len() as u32;
    }
    Ok(block)
}

const CUSTOM_ENTRY: usize = 12;

/// Attach `value` under `guid` to the item whose chain starts at `head`. A value attached
/// before under the same GUID is replaced where it is; a new one goes first in the chain.
pub(super) fn set_custom(
    head: &mut i32,
    guid: Guid,
    value: &Value,
    type_index: usize,
    code_page: &'static Encoding,
    data: &mut Data,
    guids: &mut Guids,
) -> Result<(), MsftError> {
    let value = value_field(&Stored::Value(value.clone()), type_index, code_page, data)?;
    let directory = &mut data.custom;
    let read = |directory: &[u8], at: usize| {
        let mut bytes = [0; 4];
        bytes.copy_from_slice(&directory[at..at + 4]);
        i32::from_le_bytes(bytes)
    };
    let mut at = *head;
    while at != -1 {
        let entry = at as usize;
        if guids.guid(read(directory, entry)) == guid {
            directory[entry + 4..entry + 8].copy_from_slice(&value.to_le_bytes());
            return Ok(());
        }
        at = read(directory, entry + 8);
    }
    let offset = directory.len() as i32;
    let guid = guids.add(guid, -1)?;
    directory.reserve(CUSTOM_ENTRY);
    for field in [guid, value, *head] {
        directory.extend(field.to_le_bytes());
    }
    *head = offset;
    Ok(())
}
