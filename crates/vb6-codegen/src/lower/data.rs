//! Storage kinds of bound declarations, and the module's two data blocks.

use vb6_sema::sema::{ArrayBound, BoundModule, BoundTypeDecl, BoundVar, VbaType};

use crate::module_data::{layout_module_data, DataItem, DataKind, LayoutError};

use super::LowerError;

impl From<LayoutError> for LowerError {
    fn from(error: LayoutError) -> Self {
        match error {
            LayoutError::TooLarge => LowerError::DataTooLarge,
            LayoutError::Empty => LowerError::UnsupportedType,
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
pub(super) fn module_data(module: &BoundModule) -> Result<ModuleData, LowerError> {
    let mut indices = Vec::new();
    let mut items = Vec::new();
    for (var_idx, var) in module.module_vars.iter().enumerate() {
        if !var.is_const {
            // A standard module cannot declare `WithEvents`.
            if var.with_events {
                return Err(LowerError::UnsupportedNode);
            }
            indices.push(var_idx);
            let kind = variable_kind(module, var)?;
            items.push(DataItem { kind, is_public: var.is_public });
        }
    }
    let layout = layout_module_data(&items)?;
    let variables = layout
        .placements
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
    Ok(ModuleData { variables, size: layout.size })
}

/// The storage kind of a `Dim`/`Static` declaration.
pub(super) fn variable_kind(
    module: &BoundModule,
    var: &BoundVar,
) -> Result<DataKind, LowerError> {
    if var.unevaluated {
        return Err(LowerError::UnsupportedNode);
    }
    Kinds { module }.of_declared(&var.vba_type, var.fixed_string_len, var.array_dims)
}

struct Kinds<'a> {
    module: &'a BoundModule,
}

impl Kinds<'_> {
    /// The kind of a declared variable; `dimensions` is set for a fixed-size
    /// array.
    fn of_declared(
        &self,
        ty: &VbaType,
        fixed_len: Option<u16>,
        dimensions: Option<u16>,
    ) -> Result<DataKind, LowerError> {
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
        open: &mut Vec<u32>,
    ) -> Result<DataKind, LowerError> {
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
            VbaType::Any => return Err(LowerError::UnsupportedType),
            VbaType::UserDefined(sym) => return self.of_named(*sym, open),
        })
    }

    fn of_named(&self, sym: u32, open: &mut Vec<u32>) -> Result<DataKind, LowerError> {
        if self.module.class_field_info.contains_key(&sym) {
            return Ok(DataKind::Object);
        }
        if self.module.enum_decls.iter().any(|decl| decl.sym_id == sym) {
            return Ok(DataKind::Long);
        }
        let decl = self.module.type_decls.iter().find(|decl| decl.sym_id == sym);
        let decl = decl.ok_or(LowerError::Unresolved)?;
        if open.contains(&sym) {
            return Err(LowerError::UnsupportedType);
        }
        open.push(sym);
        let record = self.of_record(decl, open);
        open.pop();
        record
    }

    fn of_record(
        &self,
        decl: &BoundTypeDecl,
        open: &mut Vec<u32>,
    ) -> Result<DataKind, LowerError> {
        let mut members = Vec::with_capacity(decl.members.len());
        for member in &decl.members {
            if member.unevaluated {
                return Err(LowerError::UnsupportedNode);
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
fn element_count(bounds: &[ArrayBound]) -> Result<u32, LowerError> {
    bounds.iter().try_fold(1u32, |count, bound| {
        bound
            .upper
            .checked_sub(bound.lower)
            .and_then(|extent| extent.checked_add(1))
            .and_then(|extent| u32::try_from(extent).ok())
            .and_then(|extent| count.checked_mul(extent))
            .ok_or(LowerError::DataTooLarge)
    })
}
