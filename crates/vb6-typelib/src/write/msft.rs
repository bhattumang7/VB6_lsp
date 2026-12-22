//! The bytes of a type library file in the `MSFT` format, made from its creation calls.
//!
//! The file is a header, the offsets of the type descriptions, a directory of fifteen segments,
//! the segments, and then one block of member records per type that has members.

mod coerce;
mod file;
mod layout;
mod records;
mod tables;

use std::fmt;

use encoding_rs::Encoding;

use super::*;
use records::Data;
pub(super) use tables::{dispatch_type, DISPATCH_IDS};
use tables::{Guids, Imports, Names, Strings};

/// Why a list of calls has no file.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum MsftError {
    /// The list does not end in its only `Save`.
    NotSaved,
    /// A call names a type that is never created.
    NoSuchType(usize),
    /// A call names a member or implemented type that type does not have, or inserts past the end.
    NoSuchMember { type_index: usize, index: usize },
    /// The text has a character the code page lacks.
    Unmappable(String),
    /// The text, record or table does not fit the field that holds its length.
    TooLong(String),
    /// The type contains, or derives from, itself.
    Circular(usize),
    /// A parameter is flagged as having a default and none is given.
    BadDefault(String),
    /// An argument is outside what the call accepts.
    InvalidArgument(&'static str),
    /// The call does not apply to a type of this kind.
    WrongKind(usize),
    /// The type cannot be a base of, or implemented by, this one.
    BadImplementedType(usize),
    /// An index or a number of names is not the one the type expects.
    ElementNotFound(usize),
    /// The type of this index has the name of an earlier one.
    NameConflict(usize),
    /// Two members have a name that they cannot share.
    AmbiguousName(usize),
    /// The accessors of one property, or a property and a method, do not agree.
    InconsistentAccessors(usize),
    /// Two members have an identifier that they cannot share.
    DuplicateMember(usize),
    /// Function table offsets chosen by the caller collide.
    OverlappingSlot(usize),
    /// A value or element type does not fit where it is used.
    TypeMismatch(usize),
    /// Two things have a GUID that only one of them can have.
    DuplicateGuid,
    /// A variant type that cannot be used here.
    BadType(u16),
    /// A default value is out of the range of its parameter's type.
    Overflow(usize),
    /// A fixed array without elements, or larger than any value can be.
    SizeTooBig,
}

impl fmt::Display for MsftError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            MsftError::NotSaved => write!(f, "the library is not saved by its last call"),
            MsftError::NoSuchType(n) => write!(f, "there is no type {n}"),
            MsftError::NoSuchMember { type_index, index } => {
                write!(f, "type {type_index} has no member {index}")
            }
            MsftError::Unmappable(s) => write!(f, "`{s}` cannot be written in the code page"),
            MsftError::TooLong(s) => write!(f, "`{s}` is too long for a type library"),
            MsftError::Circular(n) => write!(f, "type {n} contains or derives from itself"),
            MsftError::BadDefault(s) => write!(f, "a default value of `{s}` is missing"),
            MsftError::InvalidArgument(s) => write!(f, "invalid argument: {s}"),
            MsftError::WrongKind(n) => write!(f, "type {n} is of the wrong kind for this"),
            MsftError::BadImplementedType(n) => {
                write!(f, "type {n} cannot implement or derive from that type")
            }
            MsftError::ElementNotFound(n) => write!(f, "type {n}: element not found"),
            MsftError::NameConflict(n) => write!(f, "type {n}: the name is taken"),
            MsftError::AmbiguousName(n) => write!(f, "type {n}: ambiguous name"),
            MsftError::InconsistentAccessors(n) => {
                write!(f, "type {n}: inconsistent property functions")
            }
            MsftError::DuplicateMember(n) => write!(f, "type {n}: duplicate member"),
            MsftError::OverlappingSlot(n) => {
                write!(f, "type {n}: overlapping function table offsets")
            }
            MsftError::TypeMismatch(n) => write!(f, "type {n}: type mismatch"),
            MsftError::DuplicateGuid => write!(f, "two things have the same GUID"),
            MsftError::BadType(vt) => write!(f, "variant type {vt} cannot be used here"),
            MsftError::Overflow(n) => write!(f, "type {n}: a default value is out of range"),
            MsftError::SizeTooBig => write!(f, "a fixed array has no elements or is too large"),
        }
    }
}

impl std::error::Error for MsftError {}

/// The size of one type description.
const LIBFLAG_FHASDISKIMAGE: u16 = 8;
const KEPT_LIBRARY_FLAGS: u16 = 7;
const TYPEINFO_SIZE: usize = 0x64;
const TYPEFLAG_FDUAL: u16 = 0x40;
const TYPEFLAG_FAPPOBJECT: u16 = 0x1;
const TYPEFLAG_FPREDECLID: u16 = 0x8;
const TYPEFLAG_FREPLACEABLE: u16 = 0x800;
const TYPEFLAG_FDISPATCHABLE: u16 = 0x1000;
const DEFAULT_ALIGNMENT: u16 = 4;
const FUNCFLAG_FREPLACEABLE: u16 = 0x800;
const PARAMFLAG_FHASDEFAULT: u16 = 0x20;

/// A type as a member names it, with named types resolved to the number the file refers to
/// them by.
#[derive(Debug, Clone)]
enum Desc {
    Simple(u16),
    Pointer(Box<Desc>),
    SafeArray(Box<Desc>),
    FixedArray(Box<Desc>, Vec<(u32, i32)>),
    /// The offset of a type description of this library, or of an import record plus one.
    Named {
        href: i32,
        enumeration: bool,
    },
}

struct Param {
    name: i32,
    /// The type field of the parameter.
    ty: i32,
    flags: u16,
    /// The value field of the default, if it has one.
    default: Option<i32>,
}

struct Func {
    /// The member id, -1 until one is assigned.
    id: i32,
    invoke: InvokeKind,
    params: Vec<Param>,
    optional_params: i16,
    /// The function table offset the caller chose, or 0.
    vtable_offset: u16,
    /// The stored function table field, set by the layout.
    vtable_field: u16,
    result: i32,
    flags: u16,
    /// The kinds, calling convention and counts of the record.
    kinds: u16,
    /// The next accessor of the same property, set by the layout.
    next: u16,
    /// The bytes a reader needs for the description.
    needed: usize,
    name: i32,
    doc: i32,
    help_context: u32,
}

enum VarBody {
    Constant,
    Field(Desc),
}

struct Var {
    body: VarBody,
    /// The type field.
    ty: i32,
    /// The value field of a constant.
    value: i32,
    needed: usize,
    /// The member id, -1 until one is assigned.
    id: i32,
    name: i32,
    doc: i32,
}

struct Type {
    kind: Kind,
    name: i32,
    guid: i32,
    flags: u16,
    /// Whether the interface also has a dispatch side.
    dual: bool,
    version: (u16, u16),
    doc: i32,
    help_context: u32,
    alignment: u16,
    /// Where the chain of custom data starts, or -1.
    custom: i32,
    /// The base of an interface.
    base: Option<i32>,
    impl_count: usize,
    /// Where each implemented type of a class is among the references.
    implemented: Vec<usize>,
    alias: Option<(Desc, i32)>,
    /// The bytes the aliased type's description takes, rebuilt.
    alias_size: u16,
    funcs: Vec<Func>,
    vars: Vec<Var>,
    /// The sizes worked out by the layout, until a later call changes the type.
    laid: Option<layout::Laid>,
}

struct Library {
    code_page: &'static Encoding,
    locale: u32,
    name: i32,
    doc: i32,
    help_context: u32,
    /// The help file name, once one has been given; the first stays.
    help_file: Option<i32>,
    version: (u16, u16),
    guid: i32,
    flags: u16,
    custom: i32,
    types: Vec<Type>,
    names: Names,
    strings: Strings,
    guids: Guids,
    imports: Imports,
    data: Data,
    /// The records of the types classes implement.
    references: Vec<u8>,
}

/// Whether a caller may choose this member id.
fn valid_member_id(id: i32) -> bool {
    id >= 0
        || matches!(id, -1 | -8..=-4)
        || matches!(id, -999..=-500 | -3999..=-2000 | -5550..=-5000)
        || id as u32 >> 16 == 0x8001
}

impl Library {
    fn desc(&mut self, ty: &LibraryType) -> Result<Desc, MsftError> {
        Ok(match ty {
            TypeDesc::Simple(vt) => Desc::Simple(*vt),
            TypeDesc::Pointer(inner) => Desc::Pointer(Box::new(self.desc(inner)?)),
            TypeDesc::SafeArray(inner) => Desc::SafeArray(Box::new(self.desc(inner)?)),
            TypeDesc::FixedArray(inner, bounds) => {
                Desc::FixedArray(Box::new(self.desc(inner)?), bounds.clone())
            }
            TypeDesc::Named(named) => {
                let href = self.href(named)?;
                let enumeration = match named {
                    TypeRef::Local(n) => {
                        self.types.get(*n).ok_or(MsftError::NoSuchType(*n))?.kind == Kind::Enum
                    }
                    TypeRef::Imported(t) => t.kind == ImportedKind::Enum,
                    TypeRef::Dispatch => false,
                };
                Desc::Named { href, enumeration }
            }
        })
    }

    fn href(&mut self, ty: &TypeRef) -> Result<i32, MsftError> {
        match ty {
            TypeRef::Local(n) => n
                .checked_mul(TYPEINFO_SIZE)
                .and_then(|o| i32::try_from(o).ok())
                .ok_or(MsftError::NoSuchType(*n)),
            TypeRef::Imported(t) => self.imports.refer(t, &mut self.guids),
            TypeRef::Dispatch => self.imports.dispatch(&mut self.guids),
        }
    }

    /// Check a function against its type and store the descriptions and values it points at:
    /// the result first, then each parameter's type and default.
    fn function(&mut self, type_index: usize, function: &Function) -> Result<Func, MsftError> {
        let kind = self.types[type_index].kind;
        let fits = match kind {
            Kind::Interface => function.kind == FunctionKind::PureVirtual,
            Kind::DispatchInterface => function.kind == FunctionKind::Dispatch,
            Kind::Enum | Kind::Record | Kind::CoClass | Kind::Alias => false,
        };
        if !fits {
            return Err(MsftError::WrongKind(type_index));
        }
        if !valid_member_id(function.id) {
            return Err(MsftError::InvalidArgument("member id"));
        }
        if function.invoke as u32 > 8 || function.calling_convention >= 9 {
            return Err(MsftError::InvalidArgument(
                "invocation kind or calling convention",
            ));
        }
        let vtable_offset = match function.vtable_offset {
            u16::MAX => 0,
            offset if offset & 3 != 0 => {
                return Err(MsftError::InvalidArgument("function table offset"))
            }
            // A dispatch interface chooses its own offsets.
            _ if kind == Kind::DispatchInterface => 0,
            offset => offset,
        };

        let result_desc = self.desc(&function.result.ty)?;
        let result = records::descriptor(&result_desc, &mut self.data)?;
        let setter = matches!(
            function.invoke,
            InvokeKind::PropertyLet | InvokeKind::PropertySet
        );
        // A property is set by a function that returns nothing but a status.
        if setter && !(result.field < 0 && matches!(result.field as u32 >> 16 & 0x7fff, 0 | 25)) {
            return Err(MsftError::InconsistentAccessors(type_index));
        }

        let count = function.params.len();
        let too_many =
            || MsftError::TooLong(format!("the parameters of a member of type {type_index}"));
        i16::try_from(count).map_err(|_| too_many())?;
        let mut needed = records::FUNCDESC_SIZE + count * records::ELEMDESC_SIZE + result.extra;
        let mut params = Vec::with_capacity(count);
        for param in &function.params {
            let desc = self.desc(&param.ty)?;
            let ty = records::descriptor(&desc, &mut self.data)?;
            needed += ty.extra;
            let default = if param.flags & PARAMFLAG_FHASDEFAULT != 0 {
                let missing = || MsftError::BadDefault(format!("a member of type {type_index}"));
                let value = param.default.as_ref().ok_or_else(missing)?;
                let value = coerce::default_value(value, &desc, ty.mix, type_index)?;
                needed += records::PARAMDESCEX_SIZE;
                Some(records::value_field(
                    &value,
                    type_index,
                    self.code_page,
                    &mut self.data,
                )?)
            } else {
                None
            };
            params.push(Param {
                name: -1,
                ty: ty.field,
                flags: param.flags,
                default,
            });
        }

        let has_defaults = params.iter().any(|p| p.default.is_some());
        let marked = params.iter().filter(|p| p.flags & 0xc != 0).count() as u16;
        let kinds = function.kind as u16
            | (function.invoke as u16) << 3
            | u16::from(function.calling_convention) << 8
            | u16::from(has_defaults) << 12
            | (marked & 3) << 14;
        Ok(Func {
            id: function.id,
            invoke: function.invoke,
            params,
            optional_params: function.optional_params,
            vtable_offset,
            vtable_field: 0,
            result: result.field,
            flags: function.flags,
            kinds,
            next: 0,
            needed,
            name: -1,
            doc: -1,
            help_context: 0,
        })
    }

    fn set_type_flags(&mut self, type_index: usize, flags: u16) -> Result<(), MsftError> {
        let kind = self.types[type_index].kind;
        let allowed: u16 = match kind {
            Kind::Interface => 0x7bd0,
            Kind::DispatchInterface => 0x5ad0,
            Kind::CoClass => 0x063f,
            Kind::Enum | Kind::Record | Kind::Alias => 0x0210,
        };
        if flags & !allowed != 0 {
            return Err(MsftError::WrongKind(type_index));
        }
        let mut flags = flags;
        if kind == Kind::CoClass && flags & TYPEFLAG_FAPPOBJECT != 0 {
            flags |= TYPEFLAG_FPREDECLID;
        }
        if flags & TYPEFLAG_FDUAL != 0 {
            if kind != Kind::Interface {
                unimplemented!("make a dispatch interface dual");
            }
            // A dual interface refers to `IDispatch` from the moment it is declared dual.
            self.imports.dispatch(&mut self.guids)?;
            self.types[type_index].dual = true;
        } else if self.types[type_index].dual {
            unimplemented!("take the dual flag off a dual interface");
        }
        self.types[type_index].flags = flags;
        Ok(())
    }

    fn add_implemented(
        &mut self,
        type_index: usize,
        index: usize,
        ty: &TypeRef,
    ) -> Result<(), MsftError> {
        let kind = self.types[type_index].kind;
        if !matches!(
            kind,
            Kind::Interface | Kind::DispatchInterface | Kind::CoClass
        ) {
            return Err(MsftError::WrongKind(type_index));
        }
        let href = self.href(ty)?;
        // What the other type is, and the flags it passes on.
        let (other, other_flags) = match ty {
            TypeRef::Local(n) => {
                let other = self.types.get(*n).ok_or(MsftError::NoSuchType(*n))?;
                let other_kind = match other.kind {
                    Kind::Interface => Some(Kind::Interface),
                    _ if other.flags & TYPEFLAG_FDUAL != 0 => Some(Kind::Interface),
                    Kind::DispatchInterface => Some(Kind::DispatchInterface),
                    _ => None,
                };
                (other_kind, other.flags)
            }
            TypeRef::Imported(t) => {
                let dual = t.shape.flags & TYPEFLAG_FDUAL != 0;
                let other_kind = match t.kind {
                    ImportedKind::Interface => Some(Kind::Interface),
                    _ if dual => Some(Kind::Interface),
                    ImportedKind::DispatchInterface => Some(Kind::DispatchInterface),
                    _ => None,
                };
                (other_kind, t.shape.flags)
            }
            TypeRef::Dispatch => (Some(Kind::Interface), 0),
        };
        let fits = other == Some(Kind::Interface)
            || (kind == Kind::CoClass && other == Some(Kind::DispatchInterface));
        if !fits {
            return Err(MsftError::BadImplementedType(type_index));
        }
        let dispatch = self.imports.dispatch_href;
        let target = &mut self.types[type_index];
        if index != target.impl_count {
            return Err(MsftError::ElementNotFound(type_index));
        }
        target.laid = None;
        if kind == Kind::CoClass {
            let at = self.references.len();
            if let Some(&last) = target.implemented.last() {
                self.references[last + 12..last + 16].copy_from_slice(&(at as i32).to_le_bytes());
            }
            for value in [href, 0, -1, -1] {
                self.references.extend(value.to_le_bytes());
            }
            target.implemented.push(at);
            target.impl_count += 1;
            return Ok(());
        }
        if target.base.is_some() {
            return Err(MsftError::WrongKind(type_index));
        }
        if kind == Kind::DispatchInterface {
            if index != 0 {
                unimplemented!("add a second base to a dispatch interface");
            }
            // A dispatch interface only derives from `IDispatch`, which it does not record.
            if href != dispatch {
                return Err(MsftError::WrongKind(type_index));
            }
        } else {
            target.base = Some(href);
        }
        target.impl_count += 1;
        if href == dispatch {
            target.flags |= TYPEFLAG_FDISPATCHABLE;
        }
        target.flags |= other_flags & (TYPEFLAG_FDISPATCHABLE | TYPEFLAG_FREPLACEABLE);
        Ok(())
    }

    /// Whether another member of the type already has this name in a way it cannot share.
    fn check_function_name(
        &self,
        type_index: usize,
        index: usize,
        name: i32,
    ) -> Result<(), MsftError> {
        let ty = &self.types[type_index];
        let this = &ty.funcs[index];
        let clashes = ty.funcs.iter().enumerate().any(|(i, other)| {
            i != index
                && other.name == name
                && (this.invoke == InvokeKind::Method
                    || other.invoke == InvokeKind::Method
                    || other.invoke == this.invoke
                    || (this.id != -1 && other.id != -1 && this.id != other.id))
        });
        if clashes || ty.vars.iter().any(|v| v.name == name) {
            return Err(MsftError::AmbiguousName(type_index));
        }
        Ok(())
    }

    /// An enumeration has constants and a record has fields; no other kind here has variables
    /// of either sort.
    fn add_variable(
        &mut self,
        type_index: usize,
        index: usize,
        variable: &Variable,
    ) -> Result<(), MsftError> {
        let fits = match variable {
            Variable::Constant { .. } => self.types[type_index].kind == Kind::Enum,
            Variable::Field { .. } => self.types[type_index].kind == Kind::Record,
        };
        if !fits {
            return Err(MsftError::WrongKind(type_index));
        }
        if index > self.types[type_index].vars.len() {
            return Err(MsftError::NoSuchMember { type_index, index });
        }
        let mut needed = records::VARDESC_SIZE;
        let (body, ty, value) = match variable {
            Variable::Constant { value } => {
                let ty = records::descriptor(&Desc::Simple(records::VT_INT), &mut self.data)?;
                needed += records::VARIANT_SIZE;
                let value = records::value_field(
                    &records::Stored::Value(value.clone()),
                    type_index,
                    self.code_page,
                    &mut self.data,
                )?;
                (VarBody::Constant, ty, value)
            }
            Variable::Field { ty } => {
                let desc = self.desc(ty)?;
                let ty = records::descriptor(&desc, &mut self.data)?;
                (VarBody::Field(desc), ty, 0)
            }
        };
        needed += ty.extra;
        let var = Var {
            body,
            ty: ty.field,
            value,
            needed,
            id: -1,
            name: -1,
            doc: -1,
        };
        self.types[type_index].vars.insert(index, var);
        self.types[type_index].laid = None;
        Ok(())
    }

    fn type_call(&mut self, type_index: usize, call: &TypeCall) -> Result<(), MsftError> {
        if type_index >= self.types.len() {
            return Err(MsftError::NoSuchType(type_index));
        }
        let missing = |index| MsftError::NoSuchMember { type_index, index };
        match call {
            TypeCall::SetGuid(guid) => {
                let hreftype = (type_index * TYPEINFO_SIZE) as i32;
                let current = &mut self.types[type_index].guid;
                if *current != -1 {
                    self.guids.release(*current);
                    *current = -1;
                }
                // The null GUID takes the GUID away.
                if guid.0 != [0; 16] {
                    *current = self.guids.add(*guid, hreftype)?;
                    self.imports.note_dispatch(*guid, hreftype);
                }
            }
            TypeCall::SetTypeFlags(flags) => self.set_type_flags(type_index, *flags)?,
            TypeCall::SetDocString(text) => self.types[type_index].doc = self.strings.add(text)?,
            TypeCall::SetHelpContext(context) => self.types[type_index].help_context = *context,
            TypeCall::SetVersion(major, minor) => self.types[type_index].version = (*major, *minor),
            TypeCall::SetCustomData(guid, value) => records::set_custom(
                &mut self.types[type_index].custom,
                *guid,
                &Value::Integer(records::VT_I4, i64::from(*value)),
                type_index,
                self.code_page,
                &mut self.data,
                &mut self.guids,
            )?,
            TypeCall::SetAlignment(alignment) => {
                if !matches!(alignment, 1 | 2 | 4 | 8 | 16) {
                    return Err(MsftError::InvalidArgument("alignment"));
                }
                self.types[type_index].alignment = *alignment;
                self.types[type_index].laid = None;
            }
            TypeCall::AddImplementedType { index, ty } => {
                self.add_implemented(type_index, *index, ty)?
            }
            TypeCall::SetImplementedTypeFlags { index, flags } => {
                let target = &self.types[type_index];
                if *index >= target.impl_count {
                    return Err(missing(*index));
                }
                let Some(&at) = target.implemented.get(*index) else {
                    unimplemented!("set the flags of the base of an interface");
                };
                self.references[at + 4..at + 8].copy_from_slice(&i32::from(*flags).to_le_bytes());
            }
            TypeCall::SetAlias(ty) => {
                let desc = self.desc(ty)?;
                let encoded = records::descriptor(&desc, &mut self.data)?;
                // Counted in sixteen bits.
                self.types[type_index].alias_size = encoded.extra as u16;
                self.types[type_index].alias = Some((desc, encoded.field));
                self.types[type_index].laid = None;
            }
            TypeCall::AddFunction { index, function } => {
                if *index > self.types[type_index].funcs.len() {
                    return Err(missing(*index));
                }
                let func = self.function(type_index, function)?;
                let ty = &mut self.types[type_index];
                if func.flags & FUNCFLAG_FREPLACEABLE != 0 {
                    ty.flags |= TYPEFLAG_FREPLACEABLE;
                }
                ty.funcs.insert(*index, func);
                ty.laid = None;
            }
            TypeCall::SetFunctionNames { index, names } => {
                let func = self.types[type_index]
                    .funcs
                    .get(*index)
                    .ok_or_else(|| missing(*index))?;
                let Some((first, rest)) = names.split_first() else {
                    return Err(MsftError::InvalidArgument("no names"));
                };
                if func.name != -1 {
                    unimplemented!("rename a function that already has a name");
                }
                // The value a property is set to has no name.
                let setter = matches!(
                    func.invoke,
                    InvokeKind::PropertyLet | InvokeKind::PropertySet
                );
                if rest.len() + usize::from(setter) != func.params.len() {
                    return Err(MsftError::ElementNotFound(type_index));
                }
                let name = self.names.add(first)?;
                // An empty name is none, which any number of members can have.
                if name != -1 {
                    self.check_function_name(type_index, *index, name)?;
                    self.types[type_index].funcs[*index].name = name;
                    self.names
                        .names_member(name, type_index, self.types[type_index].kind);
                }
                for (number, param) in rest.iter().enumerate() {
                    let name = self.names.add(param)?;
                    self.types[type_index].funcs[*index].params[number].name = name;
                }
            }
            TypeCall::SetFunctionDocString { index, text } => {
                let doc = self.strings.add(text)?;
                self.types[type_index]
                    .funcs
                    .get_mut(*index)
                    .ok_or_else(|| missing(*index))?
                    .doc = doc;
            }
            TypeCall::SetFunctionHelpContext { index, context } => {
                self.types[type_index]
                    .funcs
                    .get_mut(*index)
                    .ok_or_else(|| missing(*index))?
                    .help_context = *context;
            }
            TypeCall::AddVariable { index, variable } => {
                self.add_variable(type_index, *index, variable)?
            }
            TypeCall::SetVariableName { index, name } => {
                let var = self.types[type_index]
                    .vars
                    .get(*index)
                    .ok_or_else(|| missing(*index))?;
                if var.name != -1 {
                    unimplemented!("rename a variable that already has a name");
                }
                let name = self.names.add(name)?;
                if name != -1 {
                    let ty = &self.types[type_index];
                    if ty.funcs.iter().any(|f| f.name == name)
                        || ty.vars.iter().any(|v| v.name == name)
                    {
                        return Err(MsftError::AmbiguousName(type_index));
                    }
                    self.types[type_index].vars[*index].name = name;
                    self.names
                        .names_member(name, type_index, self.types[type_index].kind);
                }
            }
            TypeCall::SetVariableDocString { index, text } => {
                let doc = self.strings.add(text)?;
                self.types[type_index]
                    .vars
                    .get_mut(*index)
                    .ok_or_else(|| missing(*index))?
                    .doc = doc;
            }
            TypeCall::LayOut => layout::lay_out(self, type_index)?,
        }
        Ok(())
    }

    fn call(&mut self, call: &LibraryCall) -> Result<(), MsftError> {
        match call {
            LibraryCall::SetCustomData(guid, value) => records::set_custom(
                &mut self.custom,
                *guid,
                &Value::Integer(records::VT_I4, i64::from(*value)),
                0,
                self.code_page,
                &mut self.data,
                &mut self.guids,
            )?,
            LibraryCall::SetLocale(locale) => {
                tables::check_locale(*locale);
                self.names.set_locale(*locale);
                self.locale = *locale;
            }
            LibraryCall::SetName(name) => self.name = self.names.add(name)?,
            LibraryCall::SetDocString(text) => self.doc = self.strings.add(text)?,
            LibraryCall::SetHelpContext(context) => self.help_context = *context,
            LibraryCall::SetHelpFile(text) => {
                let name = self.strings.add(text)?;
                self.help_file.get_or_insert(name);
            }
            LibraryCall::SetVersion(major, minor) => self.version = (*major, *minor),
            // The library's own GUID belongs to no type, which the table writes as -2.
            LibraryCall::SetGuid(guid) => self.guid = self.guids.add(*guid, -2)?,
            LibraryCall::SetLibraryFlags(flags) => {
                // The flag for a disk image is not kept, and there are no others above it.
                let flags = *flags & !LIBFLAG_FHASDISKIMAGE;
                if flags & !KEPT_LIBRARY_FLAGS != 0 {
                    return Err(MsftError::InvalidArgument("unknown library flags"));
                }
                self.flags = flags;
            }
            LibraryCall::CreateType { name, kind } => {
                let name = self.names.add(name)?;
                if !self.names.names_type(name, self.types.len()) {
                    return Err(MsftError::NameConflict(self.types.len()));
                }
                self.types.push(Type {
                    kind: *kind,
                    name,
                    guid: -1,
                    flags: 0,
                    dual: false,
                    version: (0, 0),
                    doc: -1,
                    help_context: 0,
                    alignment: DEFAULT_ALIGNMENT,
                    custom: -1,
                    base: None,
                    impl_count: 0,
                    implemented: Vec::new(),
                    alias: None,
                    alias_size: 0,
                    funcs: Vec::new(),
                    vars: Vec::new(),
                    laid: None,
                });
            }
            LibraryCall::Type { index, call } => self.type_call(*index, call)?,
            LibraryCall::Save => return Err(MsftError::NotSaved),
        }
        Ok(())
    }
}

/// The type library file the calls create. `code_page` is the ANSI code page its names and
/// strings are stored in: that of the machine the library is made for.
pub fn write_msft(
    calls: &[LibraryCall],
    code_page: &'static Encoding,
) -> Result<Vec<u8>, MsftError> {
    let Some((LibraryCall::Save, calls)) = calls.split_last() else {
        return Err(MsftError::NotSaved);
    };
    let mut library = Library {
        code_page,
        locale: 0,
        name: -1,
        doc: -1,
        help_context: 0,
        help_file: None,
        version: (0, 0),
        guid: -1,
        flags: 0,
        custom: -1,
        types: Vec::new(),
        names: Names::new(code_page),
        strings: Strings::new(code_page),
        guids: Guids::new(),
        imports: Imports::new(code_page),
        data: Data::default(),
        references: Vec::new(),
    };
    for call in calls {
        library.call(call)?;
    }
    file::write(library)
}
