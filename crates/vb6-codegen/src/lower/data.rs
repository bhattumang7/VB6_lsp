//! Storage kinds of bound declarations, and the module's two data blocks.

use std::collections::{HashMap, HashSet};

use vb6_sema::sema::{BoundModule, BoundTypeDecl, BoundVar, VbaType};
use vb6_syntax::frontend::ast::{AstLit, ExprArena, ExprNode, UnOpKind};
use vb6_syntax::support::arena::NodeId;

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
pub(super) fn module_data(
    module: &BoundModule,
    arena: &ExprArena,
) -> Result<ModuleData, LowerError> {
    let kinds = Kinds { module, arena };
    let declarations = module_declarations(module, arena);
    let mut indices = Vec::new();
    let mut items = Vec::new();
    for (var_idx, var) in module.module_vars.iter().enumerate() {
        if !var.is_const {
            indices.push(var_idx);
            // `WithEvents` is refused in a standard module.
            // The string length and the bounds of a module-level declaration
            // may be on its syntax node only.
            let mut fixed_len = var.fixed_string_len;
            let mut dimensions = var.array_dims;
            if let Some(&(type_node, bounds)) = declarations.get(&var.sym_id) {
                fixed_len = fixed_len.or(kinds.fixed_len(type_node)?);
                dimensions = dimensions.or(kinds.dimensions(bounds));
            }
            let kind = kinds.of_declared(&var.vba_type, fixed_len, dimensions)?;
            items.push(DataItem { kind, with_events: false });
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
    arena: &ExprArena,
    var: &BoundVar,
) -> Result<DataKind, LowerError> {
    Kinds { module, arena }.of_declared(&var.vba_type, var.fixed_string_len, var.array_dims)
}

/// Type and bounds nodes of the declarations outside procedures, types and
/// enums, by name.
fn module_declarations(
    module: &BoundModule,
    arena: &ExprArena,
) -> HashMap<u32, (Option<NodeId>, Option<NodeId>)> {
    let mut inner = HashSet::new();
    let mut open: Vec<NodeId> = module
        .procs
        .iter()
        .filter(|proc| proc.body != u32::MAX)
        .map(|proc| NodeId(proc.body))
        .collect();
    for index in 0..arena.len() {
        let node = arena.get(NodeId(index as u32));
        if let ExprNode::TypeDecl { members, .. } | ExprNode::EnumDecl { members, .. } = node {
            open.extend(members);
        }
    }
    while let Some(id) = open.pop() {
        if inner.insert(id.0) {
            arena.get(id).for_each_child(&mut |child| open.push(child));
        }
    }
    (0..arena.len() as u32)
        .filter(|index| !inner.contains(index))
        .filter_map(|index| match arena.get(NodeId(index)) {
            ExprNode::DimItem { name, type_node, bounds, .. } => {
                Some((*name, (*type_node, *bounds)))
            }
            _ => None,
        })
        .collect()
}

struct Kinds<'a> {
    module: &'a BoundModule,
    arena: &'a ExprArena,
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

    fn fixed_len(&self, type_node: Option<NodeId>) -> Result<Option<u16>, LowerError> {
        match type_node.map(|node| self.arena.get(node)) {
            Some(ExprNode::StringType { fixed_len: Some(len) }) => {
                let len = self.literal(*len)?;
                Ok(Some(u16::try_from(len).map_err(|_| LowerError::DataTooLarge)?))
            }
            _ => Ok(None),
        }
    }

    fn dimensions(&self, bounds: Option<NodeId>) -> Option<u16> {
        match bounds.map(|node| self.arena.get(node)) {
            Some(ExprNode::ArgList { args }) if !args.is_empty() => Some(args.len() as u16),
            _ => None,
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

    /// Member lengths and bounds are read from the declaration itself.
    fn of_record(
        &self,
        decl: &BoundTypeDecl,
        open: &mut Vec<u32>,
    ) -> Result<DataKind, LowerError> {
        let items = (0..self.arena.len())
            .find_map(|index| match self.arena.get(NodeId(index as u32)) {
                ExprNode::TypeDecl { name, members } if *name == decl.sym_id => Some(members),
                _ => None,
            })
            .ok_or(LowerError::Unresolved)?;
        let items = items.iter().filter_map(|&id| match self.arena.get(id) {
            ExprNode::DimItem { type_node, bounds, .. } => Some((*type_node, *bounds)),
            _ => None,
        });
        let mut members = Vec::with_capacity(decl.members.len());
        for (member, (type_node, bounds)) in decl.members.iter().zip(items) {
            let fixed_len = self.fixed_len(type_node)?;
            let kind = match &member.vba_type {
                VbaType::Array(element) => match self.element_count(bounds)? {
                    Some(elements) => DataKind::InlineArray {
                        element: Box::new(self.of_type(element, fixed_len, open)?),
                        elements,
                    },
                    None => DataKind::DynamicArray,
                },
                other => self.of_type(other, fixed_len, open)?,
            };
            members.push(kind);
        }
        Ok(DataKind::Record(members))
    }

    /// Elements in a bounds list; `None` for `()`.
    fn element_count(&self, bounds: Option<NodeId>) -> Result<Option<u32>, LowerError> {
        let Some(ExprNode::ArgList { args }) = bounds.map(|node| self.arena.get(node)) else {
            return Ok(None);
        };
        if args.is_empty() {
            return Ok(None);
        }
        let mut count: u32 = 1;
        for &dimension in args {
            let (lower, upper) = match self.arena.get(dimension) {
                ExprNode::RangeTo { lo, hi } => (self.literal(*lo)?, self.literal(*hi)?),
                _ => (self.option_base(), self.literal(dimension)?),
            };
            let extent = upper.checked_sub(lower).and_then(|n| n.checked_add(1));
            count = extent
                .and_then(|n| u32::try_from(n).ok())
                .and_then(|n| count.checked_mul(n))
                .ok_or(LowerError::DataTooLarge)?;
        }
        Ok(Some(count))
    }

    fn option_base(&self) -> i64 {
        (0..self.arena.len())
            .find_map(|index| match self.arena.get(NodeId(index as u32)) {
                ExprNode::OptionBase { value } => Some(i64::from(*value)),
                _ => None,
            })
            .unwrap_or(0)
    }

    /// An integer literal, possibly negated or parenthesised. Named and
    /// computed constants are not evaluated here.
    fn literal(&self, node: NodeId) -> Result<i64, LowerError> {
        match self.arena.get(node) {
            ExprNode::Literal { lit: AstLit::Int(n) } => Ok(i64::from(*n)),
            ExprNode::Literal { lit: AstLit::Long(n) } => Ok(i64::from(*n)),
            ExprNode::UnOp { op: UnOpKind::Neg, operand } => Ok(-self.literal(*operand)?),
            ExprNode::Paren { inner } => self.literal(*inner),
            _ => Err(LowerError::UnsupportedNode),
        }
    }
}
