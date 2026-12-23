//! Storage kinds of bound declarations, and the module's two data blocks.

use vb6_sema::sema::{ArrayBound, BoundModule, BoundTypeDecl, BoundVar, VbaType};

use crate::module_data::{layout_module_data, DataBlock, DataItem, DataKind, LayoutError};

use super::class::ClassPlaces;
use super::project::{named_type, NamedType};
use super::{LowerError, LowerErrorKind};

impl From<LayoutError> for LowerErrorKind {
    fn from(error: LayoutError) -> Self {
        match error {
            LayoutError::TooLarge => LowerErrorKind::DataTooLarge,
            LayoutError::Empty => LowerErrorKind::UnsupportedType,
        }
    }
}

/// One module-level variable and its place in the module's data.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ModuleVariable {
    /// Index into `BoundModule::module_vars`.
    pub var_idx: usize,
    pub sym_id: u32,
    pub offset: u16,
    pub kind: DataKind,
}

/// The module-level variables of a standard module.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ModuleData {
    /// In the order the block is filled. `Const`s have no storage.
    pub variables: Vec<ModuleVariable>,
    pub size: u16,
}

/// One `Static` local and its place in the module's static data.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct StaticVariable {
    pub proc_idx: usize,
    pub local_idx: usize,
    pub sym_id: u32,
    pub offset: u16,
    pub kind: DataKind,
}

/// The `Static` locals of a module, kept apart from its module-level data.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct StaticData {
    /// In procedure order, then declaration order.
    pub variables: Vec<StaticVariable>,
    pub size: u16,
}

/// Lay out the module-level variables.
pub(super) fn module_data<'m>(
    module: &'m BoundModule,
    project: &[Option<&'m BoundModule>],
    class: Option<ClassPlaces>,
) -> Result<ModuleData, LowerError> {
    let mut indices = Vec::new();
    let mut items = Vec::new();
    for (var_idx, var) in module.module_vars.iter().enumerate() {
        if !var.is_const {
            // A standard module cannot declare `WithEvents`; in a class it is
            // not implemented.
            if var.with_events {
                return Err(LowerErrorKind::UnsupportedNode.at(var.name_span));
            }
            indices.push(var_idx);
            let kind = variable_kind(module, project, var).map_err(|e| e.at(var.name_span))?;
            items.push(DataItem { kind, is_public: var.is_public });
        }
    }
    let place = |items: &[DataItem]| match class {
        Some(class) => (class.instance_layout)(items).map(|placements| (placements, 0)),
        None => layout_module_data(items).map(|layout| (layout.placements, layout.size)),
    };
    let (placements, size) = place(&items).map_err(|error| {
        // The variable at fault is the first whose addition cannot be laid out.
        let at_fault = (1..=items.len()).find(|&n| place(&items[..n]).is_err());
        let kind = LowerErrorKind::from(error);
        at_fault.map_or(kind.into(), |n| kind.at(module.module_vars[indices[n - 1]].name_span))
    })?;
    let variables = placements
        .iter()
        .map(|&(item, offset)| {
            let var_idx = indices[item];
            ModuleVariable {
                var_idx,
                sym_id: module.module_vars[var_idx].sym_id,
                offset,
                kind: items[item].kind.clone(),
            }
        })
        .collect();
    Ok(ModuleData { variables, size })
}

/// The storage kind of a `Dim`/`Static` declaration.
pub(super) fn variable_kind<'m>(
    module: &'m BoundModule,
    project: &[Option<&'m BoundModule>],
    var: &BoundVar,
) -> Result<DataKind, LowerErrorKind> {
    if var.unevaluated {
        return Err(LowerErrorKind::UnsupportedNode);
    }
    Kinds { module, project }.of_declared(&var.vba_type, var.fixed_string_len, var.array_dims)
}

/// Where the members of a record are within it.
pub(super) struct RecordLayout {
    /// Each member's offset and size, in declaration order.
    pub fields: Vec<(u16, i16)>,
    pub size: u16,
}

/// Lay out the record type `sym` names in `module`.
pub(super) fn record_layout<'m>(
    module: &'m BoundModule,
    project: &[Option<&'m BoundModule>],
    sym: u32,
) -> Result<RecordLayout, LowerErrorKind> {
    let kind = Kinds { module, project }.of_named(sym, &mut Vec::new())?;
    let DataKind::Record(members) = kind else {
        return Err(LowerErrorKind::UnsupportedType);
    };
    let mut block = DataBlock::default();
    let mut fields = Vec::with_capacity(members.len());
    for member in &members {
        let size = member.footprint()?.size;
        let offset = block.place(member)?;
        let size = i16::try_from(size).map_err(|_| LowerErrorKind::DataTooLarge)?;
        fields.push((offset, size));
    }
    Ok(RecordLayout { fields, size: block.size() })
}

/// The longest `String * n` whose characters are held where a variable is
/// declared; a record member or array element holds them whatever its length.
pub(super) const LONGEST_INLINE_STRING: u16 = 64;

struct Kinds<'a> {
    module: &'a BoundModule,
    project: &'a [Option<&'a BoundModule>],
}

impl Kinds<'_> {
    /// The kind of a declared variable; `dimensions` is set for a fixed-size
    /// array.
    fn of_declared(
        &self,
        ty: &VbaType,
        fixed_len: Option<u16>,
        dimensions: Option<u16>,
    ) -> Result<DataKind, LowerErrorKind> {
        // A longer variable is held elsewhere, which is not implemented.
        let long = fixed_len.is_some_and(|length| length > LONGEST_INLINE_STRING);
        if long && !matches!(ty, VbaType::Array(_)) {
            return Err(LowerErrorKind::UnsupportedType);
        }
        match ty {
            VbaType::Array(element) => Ok(match dimensions {
                Some(dimensions) => DataKind::FixedArray {
                    element: Box::new(self.of_type(element, fixed_len, &mut Vec::new())?),
                    dimensions,
                },
                None => DataKind::DynamicArray,
            }),
            other => self.of_type(other, fixed_len, &mut Vec::new()),
        }
    }

    /// `open` holds the records being expanded: one cannot contain itself.
    fn of_type(
        &self,
        ty: &VbaType,
        fixed_len: Option<u16>,
        open: &mut Vec<*const BoundTypeDecl>,
    ) -> Result<DataKind, LowerErrorKind> {
        Ok(match ty {
            VbaType::Byte => DataKind::Byte,
            VbaType::Boolean => DataKind::Boolean,
            VbaType::Integer => DataKind::Integer,
            VbaType::Long => DataKind::Long,
            VbaType::Single => DataKind::Single,
            VbaType::Double => DataKind::Double,
            VbaType::Currency => DataKind::Currency,
            VbaType::Date => DataKind::Date,
            VbaType::Decimal => DataKind::Decimal,
            VbaType::String => fixed_len.map_or(DataKind::String, DataKind::FixedString),
            VbaType::Variant => DataKind::Variant,
            VbaType::Object => DataKind::Object,
            VbaType::Array(_) => DataKind::DynamicArray,
            VbaType::Any => return Err(LowerErrorKind::UnsupportedType),
            VbaType::UserDefined(sym) => return self.of_named(*sym, open),
        })
    }

    fn of_named(
        &self,
        sym: u32,
        open: &mut Vec<*const BoundTypeDecl>,
    ) -> Result<DataKind, LowerErrorKind> {
        if self.module.class_field_info.contains_key(&sym) {
            return Ok(DataKind::Object);
        }
        let NamedType::Record { home, decl } = named_type(self.module, self.project, sym)? else {
            return Ok(DataKind::Long);
        };
        if open.contains(&std::ptr::from_ref(decl)) {
            return Err(LowerErrorKind::UnsupportedType);
        }
        open.push(decl);
        // The members' type names are those of the declaring module.
        let record = Kinds { module: home, project: self.project }.of_record(decl, open);
        open.pop();
        record
    }

    fn of_record(
        &self,
        decl: &BoundTypeDecl,
        open: &mut Vec<*const BoundTypeDecl>,
    ) -> Result<DataKind, LowerErrorKind> {
        let mut members = Vec::with_capacity(decl.members.len());
        for member in &decl.members {
            if member.unevaluated {
                return Err(LowerErrorKind::UnsupportedNode);
            }
            let kind = match &member.vba_type {
                VbaType::Array(element) => match &member.array_bounds {
                    Some(bounds) => DataKind::InlineArray {
                        element: Box::new(self.of_type(element, member.fixed_string_len, open)?),
                        elements: element_count(bounds)?,
                    },
                    None => DataKind::DynamicArray,
                },
                other => self.of_type(other, member.fixed_string_len, open)?,
            };
            members.push(kind);
        }
        Ok(DataKind::Record(members))
    }
}

/// Elements of a fixed-size array.
fn element_count(bounds: &[ArrayBound]) -> Result<u32, LowerErrorKind> {
    bounds.iter().try_fold(1u32, |count, bound| {
        bound
            .upper
            .checked_sub(bound.lower)
            .and_then(|extent| extent.checked_add(1))
            .and_then(|extent| u32::try_from(extent).ok())
            .and_then(|extent| count.checked_mul(extent))
            .ok_or(LowerErrorKind::DataTooLarge)
    })
}
