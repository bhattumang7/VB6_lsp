//! What releasing a variable takes, from how it is declared.

use vb6_sema::sema::{ArrayBound, BoundModule, VbaType};

use crate::{ArrayType, SlotKind};

/// The longest `String * n` that is certain to be stored in place with nothing to release.
const LONGEST_PLAIN_FIXED_STRING: u16 = 64;
/// The most bytes the elements of a fixed-size array may take.
const MOST_FIXED_DATA: u64 = 0xFFE8;

/// Static storage whose size cannot change.
const STATIC_FIXED: u16 = 0x0012;
const EMBEDDED: u16 = 0x0004;
const HAS_ELEMENT_TYPE: u16 = 0x0080;
const STRING_ELEMENTS: u16 = 0x0100;
const VARIANT_ELEMENTS: u16 = 0x0800;

/// A declaration, as far as its storage goes.
pub(crate) struct Declared<'a> {
    pub vba_type: &'a VbaType,
    /// The length of a `String * n`.
    pub fixed_length: Option<u16>,
    /// The number of dimensions of a fixed-size array.
    pub dimensions: Option<u16>,
    pub bounds: Option<&'a [ArrayBound]>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum KindError {
    /// The variable's frame or data entry cannot be described.
    Unsupported,
    /// The elements of a fixed-size array take more than the language allows.
    ArrayTooLarge,
}

pub(crate) fn slot_kind(
    module: &BoundModule,
    declared: &Declared,
) -> Result<SlotKind, KindError> {
    match declared.vba_type {
        VbaType::Array(element) => match declared.dimensions {
            None if declared.fixed_length.is_none() => dynamic_array(module, element),
            // Arrays of fixed-length strings are not implemented.
            None => Err(KindError::Unsupported),
            Some(1) => fixed_array(element, declared),
            // The order of the bounds of several dimensions is not implemented.
            Some(_) => Err(KindError::Unsupported),
        },
        other => scalar_kind(module, other, declared.fixed_length).ok_or(KindError::Unsupported),
    }
}

fn scalar_kind(
    module: &BoundModule,
    vba_type: &VbaType,
    fixed_length: Option<u16>,
) -> Option<SlotKind> {
    if let Some(length) = fixed_length {
        return (length <= LONGEST_PLAIN_FIXED_STRING).then_some(SlotKind::Plain);
    }
    match vba_type {
        VbaType::String => Some(SlotKind::Text),
        VbaType::Variant => Some(SlotKind::Variant),
        VbaType::Object => Some(SlotKind::Object),
        VbaType::UserDefined(name) if module.class_field_info.contains_key(name) => {
            Some(SlotKind::Object)
        }
        other => is_plain(module, other, &mut Vec::new()).then_some(SlotKind::Plain),
    }
}

/// Whether a value of a type holds nothing that has to be released or converted: a number, or a
/// record made only of such values.
fn is_plain(module: &BoundModule, vba_type: &VbaType, open: &mut Vec<u32>) -> bool {
    match vba_type {
        VbaType::Byte
        | VbaType::Boolean
        | VbaType::Integer
        | VbaType::Long
        | VbaType::Single
        | VbaType::Double
        | VbaType::Currency
        | VbaType::Date => true,
        VbaType::UserDefined(name) => {
            if module.enum_decls.iter().any(|e| e.sym_id == *name) {
                return true;
            }
            let Some(record) = module.type_decls.iter().find(|t| t.sym_id == *name) else {
                return false;
            };
            if open.contains(name) {
                return false;
            }
            open.push(*name);
            let plain = record.members.iter().all(|member| {
                let held = match &member.vba_type {
                    VbaType::Array(element) if member.array_dims.is_some() => element,
                    other => other,
                };
                member.fixed_string_len.is_none() && is_plain(module, held, open)
            });
            open.pop();
            plain
        }
        VbaType::String
        | VbaType::Variant
        | VbaType::Object
        | VbaType::Decimal
        | VbaType::Any
        | VbaType::Array(_) => false,
    }
}

fn dynamic_array(module: &BoundModule, element: &VbaType) -> Result<SlotKind, KindError> {
    let element = scalar_kind(module, element, None).ok_or(KindError::Unsupported)?;
    Ok(SlotKind::Array(Box::new(ArrayType {
        in_frame: false,
        no_header: true,
        opaque: false,
        element,
        element_code: 0,
        header: Vec::new(),
        header_target: None,
    })))
}

/// A one-dimensional array of fixed size, with the descriptor it starts out with.
///
/// Arrays of objects, records, enumerations and fixed-length strings are not implemented.
fn fixed_array(element: &VbaType, declared: &Declared) -> Result<SlotKind, KindError> {
    if declared.fixed_length.is_some() {
        return Err(KindError::Unsupported);
    }
    let (element_code, size, features, kind) = match element {
        VbaType::Byte => (17, 1_u16, 0, SlotKind::Plain),
        VbaType::Boolean => (11, 2, 0, SlotKind::Plain),
        VbaType::Integer => (2, 2, 0, SlotKind::Plain),
        VbaType::Long => (3, 4, 0, SlotKind::Plain),
        VbaType::Single => (4, 4, 0, SlotKind::Plain),
        VbaType::Double => (5, 8, 0, SlotKind::Plain),
        VbaType::Currency => (6, 8, 0, SlotKind::Plain),
        VbaType::Date => (7, 8, 0, SlotKind::Plain),
        VbaType::String => (8, 4, STRING_ELEMENTS, SlotKind::Text),
        VbaType::Variant => (12, 16, VARIANT_ELEMENTS, SlotKind::Variant),
        VbaType::Object
        | VbaType::UserDefined(_)
        | VbaType::Decimal
        | VbaType::Any
        | VbaType::Array(_) => return Err(KindError::Unsupported),
    };
    let Some([bound]) = declared.bounds else {
        return Err(KindError::Unsupported);
    };
    let count = bound
        .upper
        .checked_sub(bound.lower)
        .and_then(|span| span.checked_add(1))
        .and_then(|count| u64::try_from(count).ok())
        .ok_or(KindError::Unsupported)?;
    if count > MOST_FIXED_DATA || count * u64::from(size) > MOST_FIXED_DATA {
        return Err(KindError::ArrayTooLarge);
    }
    let lower = i32::try_from(bound.lower).map_err(|_| KindError::Unsupported)?;

    let features = STATIC_FIXED | EMBEDDED | HAS_ELEMENT_TYPE | features;
    let mut header = Vec::with_capacity(0x18);
    header.extend(1u16.to_le_bytes());
    header.extend(features.to_le_bytes());
    header.extend(u32::from(size).to_le_bytes());
    // No locks and no data yet.
    header.extend([0; 8]);
    // The count is at most the largest data size.
    header.extend((count as u32).to_le_bytes());
    header.extend(lower.to_le_bytes());
    Ok(SlotKind::Array(Box::new(ArrayType {
        in_frame: false,
        no_header: false,
        opaque: false,
        element: kind,
        element_code,
        header,
        header_target: None,
    })))
}
