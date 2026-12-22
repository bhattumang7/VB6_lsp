//! What releasing a variable takes, from how it is declared.

use std::collections::HashMap;

use vb6_image::Arenas;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{
    ArrayBound, BoundModule, BoundTypeDecl, BoundTypeMember, ExternalDecl, VbaType,
};

use crate::procedure::ReleaseTable;
use crate::{ArrayType, ModuleDataRecords, RecordType, Slot, SlotKind};

/// The longest `String * n` that is certain to be stored in place with nothing to release.
const LONGEST_PLAIN_FIXED_STRING: u16 = 64;
/// The most bytes the elements of a fixed-size array, or a record, may take.
const MOST_FIXED_DATA: u64 = 0xFFE8;
/// The alignment no record member exceeds.
const MOST_ALIGNMENT: u64 = 4;

/// Static storage whose size cannot change.
const STATIC_FIXED: u16 = 0x0012;
const EMBEDDED: u16 = 0x0004;
const HAS_ELEMENT_TYPE: u16 = 0x0080;
/// The element type code of a type the source declares.
const USER_DEFINED_CODE: u8 = 0x1D;
const STRING_ELEMENTS: u16 = 0x0100;
const VARIANT_ELEMENTS: u16 = 0x0800;
const HAS_INTERFACE_ID: u16 = 0x0040;
const DISPATCH_ELEMENTS: u16 = 0x0400;

/// `IID_IDispatch`, the interface of an element declared `As Object`.
const DISPATCH_INTERFACE: [u8; 16] =
    [0x00, 0x04, 0x02, 0x00, 0, 0, 0, 0, 0xC0, 0, 0, 0, 0, 0, 0, 0x46];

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

/// The bytes a value takes in memory and once converted for a file or an external call, and the
/// multiple it starts on in both.
#[derive(Debug, Clone, Copy)]
struct Extent {
    size: u64,
    converted: u64,
    alignment: u64,
}

impl Extent {
    fn same(size: u64) -> Self {
        Extent { size, converted: size, alignment: size.min(MOST_ALIGNMENT) }
    }
}

/// The `Type` and `Enum` declarations a module's type names stand for, by lower-case name: the
/// declaring module and the declaration.
pub(crate) type NamedTypes = HashMap<String, (usize, ExternalDecl)>;

/// One module as the types of its declarations are found.
/// The classes of the project a module names, by lowercase name, with their modules.
pub(crate) type ClassNames = std::collections::BTreeMap<String, usize>;

pub(crate) struct TypedModule<'a> {
    pub bound: &'a BoundModule,
    /// The symbols of `bound` are those of this scanner.
    pub context: &'a ScannerContext,
    pub named: &'a NamedTypes,
    /// The classes of the project `bound` names.
    pub classes: &'a ClassNames,
}

/// Describes the variables of one module; record layouts go into the project's descriptions.
pub(crate) struct Kinds<'a> {
    pub modules: &'a [TypedModule<'a>],
    /// The module whose variables are described.
    pub index: usize,
    pub arenas: &'a mut Arenas,
    pub tables: &'a mut ModuleDataRecords,
}

impl Kinds<'_> {
    pub(crate) fn slot_kind(&mut self, declared: &Declared) -> Result<SlotKind, KindError> {
        match declared.vba_type {
            VbaType::Array(element) => match declared.dimensions {
                None => {
                    let element =
                        self.scalar(self.index, element, declared.fixed_length, &mut Vec::new())?;
                    Ok(dynamic_array(element.0))
                }
                Some(_) => {
                    let (length, bounds) = (declared.fixed_length, declared.bounds);
                    Ok(self.fixed_array(self.index, element, length, bounds, &mut Vec::new())?.0)
                }
            },
            other => match declared.fixed_length {
                Some(length) if length > LONGEST_PLAIN_FIXED_STRING => Err(KindError::Unsupported),
                Some(_) => Ok(SlotKind::Plain),
                None => Ok(match self.scalar(self.index, other, None, &mut Vec::new())?.0 {
                    // Outside a record a number needs nothing.
                    SlotKind::Number { .. } | SlotKind::Enumeration => SlotKind::Plain,
                    kind => kind,
                }),
            },
        }
    }

    /// The kind and extent of a value that is not an array, as a record member or array element,
    /// its type written in module `from`. `open` holds the records being described: one cannot
    /// contain itself.
    fn scalar(
        &mut self,
        from: usize,
        vba_type: &VbaType,
        fixed_length: Option<u16>,
        open: &mut Vec<(usize, usize)>,
    ) -> Result<(SlotKind, Extent), KindError> {
        if let Some(length) = fixed_length {
            // Two bytes a character in memory, one once converted.
            let units = u64::from(length);
            let extent = Extent { size: 2 * units, converted: units, alignment: 1 };
            return Ok((SlotKind::FixedText { length }, extent));
        }
        let number = |size: u8| (SlotKind::Number { size }, Extent::same(size.into()));
        let pointer = |kind| (kind, Extent::same(4));
        Ok(match vba_type {
            VbaType::Byte => number(1),
            VbaType::Boolean | VbaType::Integer => number(2),
            VbaType::Long | VbaType::Single => number(4),
            VbaType::Double | VbaType::Currency | VbaType::Date => number(8),
            VbaType::String => pointer(SlotKind::Text),
            VbaType::Object => pointer(SlotKind::Object),
            VbaType::Variant => (SlotKind::Variant, Extent::same(16)),
            VbaType::UserDefined(name) => {
                let modules = self.modules;
                let written = &modules[from];
                if written.bound.class_field_info.contains_key(name) {
                    pointer(SlotKind::Object)
                } else {
                    let name = written.context.sym_name(*name as usize).to_lowercase();
                    match written.named.get(&name) {
                        Some((_, ExternalDecl::Enum(_))) => {
                            (SlotKind::Enumeration, Extent::same(4))
                        }
                        Some(&(module, ExternalDecl::Type(record))) => {
                            let (record, extent) = self.record(module, record, open)?;
                            (SlotKind::Record(record), extent)
                        }
                        _ => return Err(KindError::Unsupported),
                    }
                }
            }
            VbaType::Decimal | VbaType::Any | VbaType::Array(_) => {
                return Err(KindError::Unsupported)
            }
        })
    }

    /// The kind and extent of a record member.
    fn member(
        &mut self,
        from: usize,
        member: &BoundTypeMember,
        open: &mut Vec<(usize, usize)>,
    ) -> Result<(SlotKind, Extent), KindError> {
        if member.unevaluated {
            return Err(KindError::Unsupported);
        }
        let VbaType::Array(element) = &member.vba_type else {
            return self.scalar(from, &member.vba_type, member.fixed_string_len, open);
        };
        match member.array_dims {
            None => {
                let element = self.scalar(from, element, member.fixed_string_len, open)?.0;
                Ok((dynamic_array(element), Extent::same(4)))
            }
            Some(_) => {
                let bounds = member.array_bounds.as_deref();
                let (kind, element, count) =
                    self.fixed_array(from, element, member.fixed_string_len, bounds, open)?;
                let stride = |size: u64| size.next_multiple_of(element.alignment) * count;
                let extent = Extent {
                    size: stride(element.size),
                    converted: stride(element.converted),
                    alignment: element.alignment,
                };
                Ok((kind, extent))
            }
        }
    }

    /// An array of fixed size, with the descriptor it starts out with; also the extent of one
    /// element and the number of them in all dimensions together.
    ///
    /// Arrays of class instances are not implemented.
    fn fixed_array(
        &mut self,
        from: usize,
        element: &VbaType,
        fixed_length: Option<u16>,
        bounds: Option<&[ArrayBound]>,
        open: &mut Vec<(usize, usize)>,
    ) -> Result<(SlotKind, Extent, u64), KindError> {
        let (kind, extent) = self.scalar(from, element, fixed_length, open)?;
        // How the descriptor tells what its elements are: by a type code, by an interface,
        // or, for records, by their size alone.
        let (features, element_code) = match (&kind, element) {
            (SlotKind::FixedText { .. }, _) => (HAS_ELEMENT_TYPE, 32),
            (SlotKind::Number { .. }, VbaType::Byte) => (HAS_ELEMENT_TYPE, 17),
            (SlotKind::Number { .. }, VbaType::Boolean) => (HAS_ELEMENT_TYPE, 11),
            (SlotKind::Number { .. }, VbaType::Integer) => (HAS_ELEMENT_TYPE, 2),
            (SlotKind::Number { .. }, VbaType::Long) => (HAS_ELEMENT_TYPE, 3),
            (SlotKind::Number { .. }, VbaType::Single) => (HAS_ELEMENT_TYPE, 4),
            (SlotKind::Number { .. }, VbaType::Double) => (HAS_ELEMENT_TYPE, 5),
            (SlotKind::Number { .. }, VbaType::Currency) => (HAS_ELEMENT_TYPE, 6),
            (SlotKind::Number { .. }, VbaType::Date) => (HAS_ELEMENT_TYPE, 7),
            (SlotKind::Text, _) => (HAS_ELEMENT_TYPE | STRING_ELEMENTS, 8),
            (SlotKind::Variant, _) => (HAS_ELEMENT_TYPE | VARIANT_ELEMENTS, 12),
            (SlotKind::Enumeration, _) => (HAS_ELEMENT_TYPE, USER_DEFINED_CODE),
            (SlotKind::Object, VbaType::Object) => (HAS_INTERFACE_ID | DISPATCH_ELEMENTS, 0),
            (SlotKind::Record(_), _) => (0, 0),
            _ => return Err(KindError::Unsupported),
        };
        let header_target = (features & HAS_INTERFACE_ID != 0)
            .then(|| self.tables.guid(self.arenas, DISPATCH_INTERFACE));
        // Elements are at most the largest data size.
        let size = extent.size as u32;
        let bounds = bounds.filter(|bounds| !bounds.is_empty()).ok_or(KindError::Unsupported)?;
        let (header, count) = descriptor(STATIC_FIXED | EMBEDDED | features, size, bounds)?;
        let array = SlotKind::Array(Box::new(ArrayType {
            in_frame: false,
            no_header: false,
            opaque: false,
            element: kind,
            element_code,
            header,
            header_target,
        }));
        Ok((array, extent, count))
    }

    /// Describes every record type the module declares, in order. Each has a layout, used or
    /// not. A failure names the type.
    pub(crate) fn declare_types(&mut self) -> Result<(), (KindError, u32)> {
        let module = self.modules[self.index].bound;
        for (index, record) in module.type_decls.iter().enumerate() {
            self.record(self.index, index, &mut Vec::new())
                .map_err(|error| (error, record.sym_id))?;
        }
        Ok(())
    }

    /// Describes record type `index` of module `module`. Its layout is referred to only if it
    /// releases or converts something.
    fn record(
        &mut self,
        module: usize,
        index: usize,
        open: &mut Vec<(usize, usize)>,
    ) -> Result<(RecordType, Extent), KindError> {
        if open.contains(&(module, index)) {
            return Err(KindError::Unsupported);
        }
        open.push((module, index));
        let record: &BoundTypeDecl = &self.modules[module].bound.type_decls[index];
        let mut table = ReleaseTable::record_layout();
        let (mut end, mut converted_end, mut alignment) = (0_u64, 0_u64, 1_u64);
        for member in &record.members {
            let (kind, extent) = self.member(module, member, open)?;
            let at = end.next_multiple_of(extent.alignment);
            let converted_at = converted_end.next_multiple_of(extent.alignment);
            end = at + extent.size;
            converted_end = converted_at + extent.converted;
            alignment = alignment.max(extent.alignment);
            if end > MOST_FIXED_DATA {
                return Err(KindError::Unsupported);
            }
            let slot = Slot {
                // Offsets are below 64K; the entry holds them as 16-bit patterns.
                offset: at as u16 as i16,
                number: Some(converted_at as u16),
                number_hidden: false,
                kind,
            };
            table.push(&slot).map_err(|_| KindError::Unsupported)?;
        }
        open.pop();
        let size = end.next_multiple_of(alignment);
        let converted = converted_end.next_multiple_of(alignment);
        let extent = Extent { size, converted, alignment };
        // Both sizes and the alignment fit, being bounded above.
        let ((data, links), traits) = table
            .finish_layout(size as u16, converted as u16, alignment as u8)
            .map_err(|_| KindError::Unsupported)?;
        let needed = traits.releases || traits.has_text;
        let layout = self.tables.share(self.arenas, data, links);
        let record = RecordType {
            layout: needed.then_some(layout),
            size: size as u16,
            owns_members: traits.releases,
            numbered_members: traits.has_text,
            marked: false,
        };
        Ok((record, extent))
    }
}

fn dynamic_array(element: SlotKind) -> SlotKind {
    SlotKind::Array(Box::new(ArrayType {
        in_frame: false,
        no_header: true,
        opaque: false,
        element,
        element_code: 0,
        header: Vec::new(),
        header_target: None,
    }))
}

/// The descriptor of a fixed-size array of elements of `size` bytes, and the number of them.
fn descriptor(
    features: u16,
    size: u32,
    bounds: &[ArrayBound],
) -> Result<(Vec<u8>, u64), KindError> {
    let mut count = 1_u64;
    // The descriptor lists the last dimension first.
    let mut list = Vec::with_capacity(8 * bounds.len());
    for bound in bounds.iter().rev() {
        let elements = bound
            .upper
            .checked_sub(bound.lower)
            .and_then(|span| span.checked_add(1))
            .and_then(|elements| u64::try_from(elements).ok())
            .filter(|&elements| elements > 0)
            .ok_or(KindError::Unsupported)?;
        count = count.checked_mul(elements).ok_or(KindError::ArrayTooLarge)?;
        if count > MOST_FIXED_DATA {
            return Err(KindError::ArrayTooLarge);
        }
        let lower = i32::try_from(bound.lower).map_err(|_| KindError::Unsupported)?;
        // The count is at most the largest data size.
        list.extend((elements as u32).to_le_bytes());
        list.extend(lower.to_le_bytes());
    }
    if count * u64::from(size) > MOST_FIXED_DATA {
        return Err(KindError::ArrayTooLarge);
    }

    let dimensions = u16::try_from(bounds.len()).map_err(|_| KindError::Unsupported)?;
    let mut header = Vec::with_capacity(0x10 + list.len());
    header.extend(dimensions.to_le_bytes());
    header.extend(features.to_le_bytes());
    header.extend(size.to_le_bytes());
    // No locks and no data yet.
    header.extend([0; 8]);
    header.extend(list);
    Ok((header, count))
}
