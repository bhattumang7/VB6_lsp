//! The operations that create a library, in order.

use super::{Element, FunctionKind, Guid, ImportedType, InvokeKind, TypeDesc, Value};

/// A named type as the library being created refers to it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum TypeRef {
    /// The type created `.0`th in this library, counting from 0.
    Local(usize),
    Imported(ImportedType),
    /// `IDispatch` of the OLE automation library.
    Dispatch,
}

pub type LibraryType = TypeDesc<TypeRef>;

/// The kind of a type (`TKIND_*`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Kind {
    Enum = 0,
    Record = 1,
    Interface = 3,
    DispatchInterface = 4,
    CoClass = 5,
    Alias = 6,
}

#[derive(Debug, Clone, PartialEq)]
pub struct Function {
    pub id: i32,
    pub kind: FunctionKind,
    pub invoke: InvokeKind,
    pub calling_convention: u8,
    pub params: Vec<Element<TypeRef>>,
    pub optional_params: i16,
    pub vtable_offset: u16,
    pub result: Element<TypeRef>,
    pub flags: u16,
}

#[derive(Debug, Clone, PartialEq)]
pub enum Variable {
    /// An enum member (`VAR_CONST`, typed `VT_INT`).
    Constant { value: Value },
    /// A field of a record (`VAR_PERINSTANCE`).
    Field { ty: LibraryType },
}

/// An operation on one type.
#[derive(Debug, Clone, PartialEq)]
pub enum TypeCall {
    SetGuid(Guid),
    SetTypeFlags(u16),
    SetDocString(String),
    SetHelpContext(u32),
    SetVersion(u16, u16),
    /// A 32-bit integer (`VT_I4`) attached under a GUID.
    SetCustomData(Guid, i32),
    SetAlignment(u16),
    /// Refer to a type and list it as implemented (or derived from) at `index`.
    AddImplementedType { index: usize, ty: TypeRef },
    /// `IMPLTYPEFLAG_*` bits.
    SetImplementedTypeFlags { index: usize, flags: u16 },
    SetAlias(LibraryType),
    /// Insert a function before the one now at `index`.
    AddFunction { index: usize, function: Function },
    /// The function's name followed by the names of its leading parameters.
    SetFunctionNames { index: usize, names: Vec<String> },
    SetFunctionDocString { index: usize, text: String },
    SetFunctionHelpContext { index: usize, context: u32 },
    AddVariable { index: usize, variable: Variable },
    SetVariableName { index: usize, name: String },
    SetVariableDocString { index: usize, text: String },
    LayOut,
}

#[derive(Debug, Clone, PartialEq)]
pub enum LibraryCall {
    SetCustomData(Guid, i32),
    SetLocale(u32),
    SetName(String),
    SetDocString(String),
    SetHelpContext(u32),
    SetHelpFile(String),
    SetVersion(u16, u16),
    SetGuid(Guid),
    SetLibraryFlags(u16),
    /// Append a type; it is number `n` for the `n`th of these.
    CreateType { name: String, kind: Kind },
    Type { index: usize, call: TypeCall },
    Save,
}
