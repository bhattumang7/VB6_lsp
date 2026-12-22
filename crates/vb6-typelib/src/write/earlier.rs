//! Reading the version-compatible component: the types of its library, and the interface ids its
//! file records as resources.
//!
//! A default interface's ids are in the resource of type `_IID_<class>`, an event interface's in
//! `_SRCIID_<class>`, both numbered 1: the byte size of the list, then the ids, the oldest first.
//! The last id of a list stands for the interface's own.

use encoding_rs::Encoding;
use msft_typelib::{ConstValue, FuncRecord, ResolvedHreftype, TypeDescription, TypeInfoEntry, TypeKind, TypeLib};

use super::compat::*;
use super::member_compat::EarlierMember;
use super::msft::{dispatch_type, DISPATCH_IDS};
use super::project::*;
use crate::msft::default_constant;
use crate::pe::{type_library_bytes, LocateError, Resources};

const TYPEFLAG_HIDDEN: u16 = 0x10;
const TYPEFLAG_FDUAL: u16 = 0x40;
const PARAMFLAG_FHASDEFAULT: u16 = 0x20;
const DEPTH_LIMIT: usize = 32;
const VT_DISPATCH: u16 = 9;
const VT_VARIANT: u16 = 12;
const VT_UNKNOWN: u16 = 13;
const STRING_SEGMENT: usize = 8;
/// The mark, in a library's custom data, of the tool that made it.
const TOOL_DATA: Guid = Guid::from_u128(0x50867b00_bb69_11d0_a8ff_00a0c9110059);

/// A library the component's library refers to, as it names it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct LibraryReference {
    pub id: Guid,
    pub major: u16,
    pub minor: u16,
    pub lcid: u32,
    pub file: String,
}

/// Supplies the libraries the component's library refers to.
pub trait ImportedLibraries {
    /// The bytes of the file that holds the library, `None` when it cannot be loaded.
    fn library(&self, reference: &LibraryReference) -> Option<Vec<u8>>;
}

/// Why the component could not be read.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum EarlierError {
    /// The file is not an image that records interface ids.
    MissingInformation,
    TypeLibrary(LocateError),
    /// The file is damaged: what could not be read.
    Damaged(String),
}

impl From<LocateError> for EarlierError {
    fn from(error: LocateError) -> Self {
        EarlierError::TypeLibrary(error)
    }
}

/// Reads the version-compatible component `file`, a DLL, OCX or EXE. `code_page` is the one its
/// names and strings are written in.
pub fn read_earlier_library(
    file: &[u8],
    imports: &dyn ImportedLibraries,
    code_page: &'static Encoding,
) -> Result<EarlierLibrary, EarlierError> {
    let resources = identifier_resources(file)?;
    let data = type_library_bytes(file, None)?;
    let lib = TypeLib::parse(data).map_err(|e| EarlierError::Damaged(e.to_string()))?;
    let reader = Reader { lib: &lib, imports, code_page };
    let unmarked = !lib.lib_cust_data().any(|entry| {
        lib.resolve_cust_data_entry(&entry).is_some_and(|(id, value)| {
            id.as_bytes() == TOOL_DATA.0 && matches!(value, ConstValue::I4(n) if n != 0)
        })
    });

    let mut types = Vec::new();
    // A default interface without its list ends the reading of these lists.
    let mut lists_end = false;
    for index in 0..lib.typeinfo_count() {
        let ti = lib.typeinfo(index).map_err(|e| EarlierError::Damaged(format!("type {index}: {e}")))?;
        let name = reader.name(ti.name_offset())?;
        let flags = ti.flags() as u16;
        let id = reader.guid(ti.guid_offset());
        let kind = match ti.typekind() {
            TypeKind::Enum => EarlierKind::Enum(reader.constants(&ti, index)?),
            TypeKind::Record => reader.record(&ti, index)?,
            TypeKind::Module => EarlierKind::Module,
            TypeKind::Interface => EarlierKind::Interface,
            TypeKind::Alias => EarlierKind::Alias,
            TypeKind::Union => EarlierKind::Union,
            TypeKind::CoClass => EarlierKind::CoClass { implemented: reader.implemented(&ti)? },
            TypeKind::Dispatch => {
                let mut found = reader.dispatch(&ti, index)?;
                if let Some(class) = name.strip_prefix("__") {
                    found.source_ids = recorded_ids(file, &resources, &format!("_SRCIID_{class}"))?;
                } else if flags & TYPEFLAG_HIDDEN != 0 && (name.starts_with('_') || unmarked) && !lists_end {
                    let mut class = name.chars();
                    class.next();
                    found.interface_ids = recorded_ids(file, &resources, &format!("_IID_{}", class.as_str()))?;
                    lists_end = found.interface_ids.is_none();
                }
                EarlierKind::DispatchInterface(found)
            }
            TypeKind::Unknown(kind) => return Err(EarlierError::Damaged(format!("type {index} of kind {kind}"))),
        };
        types.push(EarlierType { name, flags, id, kind });
    }
    Ok(EarlierLibrary { name: reader.name(lib.name_offset())?, unmarked, types })
}

/// The resources whose type names a list of ids: (type name, file offset of the data).
fn identifier_resources(file: &[u8]) -> Result<Vec<(String, usize)>, EarlierError> {
    if file.get(..2) != Some(b"MZ") {
        return Err(EarlierError::MissingInformation);
    }
    let pe = read_u32(file, 0x3C).ok_or(EarlierError::MissingInformation)? as usize;
    if file.get(pe..pe.saturating_add(2)) == Some(b"NE") {
        unimplemented!("read the interface id resources of a 16-bit component");
    }
    let resources = match Resources::of(file) {
        Ok(Some(resources)) => resources,
        Ok(None) | Err(LocateError::NotAnImage) => return Err(EarlierError::MissingInformation),
        Err(error) => return Err(error.into()),
    };
    let mut found = Vec::new();
    let mut records_interfaces = false;
    for kind in resources.types()? {
        let Some(name) = kind.name else { continue };
        let upper = name.to_uppercase();
        records_interfaces |= upper.starts_with("_IID_");
        if !upper.starts_with("_IID_") && !upper.starts_with("_SRCIID_") {
            continue;
        }
        let Some(first) = resources.entries(kind.target)?.into_iter().find(|e| e.name.is_none() && e.id == 1) else {
            continue;
        };
        if let Some((start, _)) = resources.first_language(first.target)? {
            found.push((name, start));
        }
    }
    match records_interfaces {
        true => Ok(found),
        false => Err(EarlierError::MissingInformation),
    }
}

fn read_u32(data: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(data.get(at..at.checked_add(4)?)?.try_into().ok()?))
}

fn recorded_ids(file: &[u8], resources: &[(String, usize)], name: &str) -> Result<Option<Vec<Guid>>, EarlierError> {
    let wanted = name.to_lowercase();
    let Some(&(_, start)) = resources.iter().find(|(n, _)| n.to_lowercase() == wanted) else {
        return Ok(None);
    };
    let damaged = || EarlierError::Damaged(format!("resource {name}"));
    let size = read_u32(file, start).ok_or_else(damaged)? as usize;
    let list = file.get(start + 4..).and_then(|rest| rest.get(..size)).ok_or_else(damaged)?;
    if !size.is_multiple_of(16) {
        return Err(damaged());
    }
    Ok(Some(list.chunks_exact(16).map(|id| Guid(id.try_into().expect("16 bytes"))).collect()))
}

/// A type that names a type of a library that cannot be loaded or no longer describes it.
struct Unresolved(MissingType);

enum Failure {
    Unresolved(MissingType),
    Error(EarlierError),
}

impl From<Unresolved> for Failure {
    fn from(unresolved: Unresolved) -> Self {
        Failure::Unresolved(unresolved.0)
    }
}

impl From<EarlierError> for Failure {
    fn from(error: EarlierError) -> Self {
        Failure::Error(error)
    }
}

/// A type found in another library.
struct External {
    reference: ImportedType,
    name: String,
    /// It is an alias that stands for an object.
    object_alias: bool,
}

struct Reader<'a, 'd> {
    lib: &'a TypeLib<'d>,
    imports: &'a dyn ImportedLibraries,
    code_page: &'static Encoding,
}

impl Reader<'_, '_> {
    fn text(&self, bytes: &[u8]) -> String {
        self.code_page.decode_without_bom_handling(bytes).0.into_owned()
    }

    fn name(&self, offset: i32) -> Result<String, EarlierError> {
        let bytes = self.lib.name_bytes(offset).ok_or_else(|| EarlierError::Damaged(format!("name at {offset}")))?;
        Ok(self.text(bytes))
    }

    fn string(&self, offset: i32) -> Option<String> {
        let at = usize::try_from(offset).ok()?;
        let bytes = self.lib.segment_data(STRING_SEGMENT)?.get(at..)?;
        let length = u16::from_le_bytes(bytes.get(..2)?.try_into().ok()?) as usize;
        Some(self.text(bytes.get(2..2 + length)?))
    }

    /// A type without a GUID has the null one.
    fn guid(&self, offset: i32) -> Guid {
        guid_of(self.lib, offset)
    }

    fn type_desc(&self, datatype: i32, depth: usize) -> Result<ProjectType, Failure> {
        let damaged = || Failure::Error(EarlierError::Damaged(format!("type description {datatype}")));
        if depth > DEPTH_LIMIT {
            return Err(damaged());
        }
        let nested = |inner| self.type_desc(inner, depth + 1).map(Box::new);
        Ok(match self.lib.type_description(datatype).ok_or_else(damaged)? {
            TypeDescription::Base(vt) => TypeDesc::Simple(vt),
            TypeDescription::Pointer(inner) => TypeDesc::Pointer(nested(inner)?),
            TypeDescription::SafeArray(inner) => TypeDesc::SafeArray(nested(inner)?),
            TypeDescription::CArray(array) => {
                let bounds = (0..usize::from(array.num_dims()))
                    .map(|i| array.bound(i).map(|b| (b.count(), b.lower_bound())).ok_or_else(damaged))
                    .collect::<Result<_, _>>()?;
                TypeDesc::FixedArray(nested(array.element_type())?, bounds)
            }
            TypeDescription::UserDefined(href) => self.named(href, depth)?,
        })
    }

    fn named(&self, href: i32, depth: usize) -> Result<ProjectType, Failure> {
        let damaged = || Failure::Error(EarlierError::Damaged(format!("type reference {href}")));
        Ok(match self.lib.resolve_hreftype_full(href).ok_or_else(damaged)? {
            ResolvedHreftype::Internal(index) => {
                let ti = self.lib.typeinfo(index).map_err(|_| damaged())?;
                let name = self.name(ti.name_offset())?;
                TypeDesc::Named(match ti.typekind() {
                    TypeKind::Enum => NamedType::Enum(name),
                    TypeKind::Record | TypeKind::Union => NamedType::Record(name),
                    TypeKind::Interface | TypeKind::Dispatch | TypeKind::CoClass => {
                        NamedType::Class(name.strip_prefix('_').map(str::to_string).unwrap_or(name))
                    }
                    TypeKind::Alias => return self.type_desc(ti.datatype1(), depth + 1),
                    TypeKind::Module | TypeKind::Unknown(_) => return Err(damaged()),
                })
            }
            ResolvedHreftype::External { .. } => {
                let found = self.external(href, depth)?;
                TypeDesc::Named(match found.object_alias {
                    true => NamedType::ObjectAlias(found.reference),
                    false => NamedType::Imported(found.reference),
                })
            }
        })
    }

    /// The type of another library that `href` refers to.
    fn external(&self, href: i32, depth: usize) -> Result<External, Failure> {
        let damaged = || Failure::Error(EarlierError::Damaged(format!("type reference {href}")));
        let Some(ResolvedHreftype::External { imp_info, imp_file }) = self.lib.resolve_hreftype_full(href) else {
            return Err(damaged());
        };
        let file = imp_file.ok_or_else(damaged)?;
        let reference = LibraryReference {
            id: self.guid(file.guid_offset()),
            major: file.major_version(),
            minor: file.minor_version(),
            lcid: file.lcid() as u32,
            file: self.text(file.filename_bytes().ok_or_else(damaged)?),
        };
        let held = self.imports.library(&reference).ok_or(Unresolved(MissingType::Library))?;
        let data = type_library_bytes(&held, None).map_err(|_| Unresolved(MissingType::Library))?;
        let other = TypeLib::parse(data).map_err(|_| Unresolved(MissingType::Library))?;
        let index = if imp_info.flags() & 0x1_0000 != 0 {
            let wanted = self.guid(imp_info.guid_offset());
            (0..other.typeinfo_count())
                .find(|&i| other.typeinfo(i).is_ok_and(|ti| guid_of(&other, ti.guid_offset()) == wanted))
                .ok_or(Unresolved(MissingType::Type))?
        } else {
            usize::try_from(imp_info.guid_offset()).map_err(|_| damaged())?
        };
        let ti = other.typeinfo(index).map_err(|_| Unresolved(MissingType::Type))?;
        let reader = Reader { lib: &other, imports: self.imports, code_page: self.code_page };
        let (kind, object_alias) = match ti.typekind() {
            TypeKind::Enum => (ImportedKind::Enum, false),
            TypeKind::Record | TypeKind::Union => (ImportedKind::Record, false),
            TypeKind::Interface => (ImportedKind::Interface, false),
            TypeKind::Dispatch => (ImportedKind::DispatchInterface, false),
            TypeKind::CoClass => (ImportedKind::Class, false),
            TypeKind::Alias => {
                let (of_variant, object) = reader.alias_target(ti.datatype1(), 0)?;
                (ImportedKind::Alias { of_variant }, object)
            }
            TypeKind::Module | TypeKind::Unknown(_) => return Err(damaged()),
        };
        let shape = reader.shape(&ti, index, depth)?;
        Ok(External {
            name: reader.name(ti.name_offset())?,
            object_alias,
            reference: ImportedType {
                library: reference.id,
                major: reference.major,
                minor: reference.minor,
                lcid: reference.lcid,
                file: reference.file,
                type_guid: guid_of(&other, ti.guid_offset()),
                kind,
                shape,
            },
        })
    }

    /// How the type at `index` of this library is laid out.
    fn shape(&self, ti: &TypeInfoEntry<'_>, index: usize, depth: usize) -> Result<TypeShape, Failure> {
        let flags = ti.flags() as u16;
        let derivable = match ti.typekind() {
            TypeKind::Interface => true,
            TypeKind::Dispatch => flags & TYPEFLAG_FDUAL != 0,
            _ => false,
        };
        let interface = match derivable {
            false => None,
            true => Some(InterfaceShape {
                depth: ti.datatype2() as u16,
                inherited: (ti.datatype2() as u32 >> 16) as u16,
                functions: self.lib.funcs(ti).count() as u16,
                table_size: ti.cb_size_vft() as u16,
                member_ids: self.member_ids(ti, depth)?,
            }),
        };
        Ok(TypeShape {
            index: index as u32,
            size: ti.size() as u32,
            alignment: (ti.typekind_raw() >> 11) as u16 & 0x1f,
            flags,
            interface,
        })
    }

    /// The member ids of an interface and everything it derives from.
    fn member_ids(&self, ti: &TypeInfoEntry<'_>, depth: usize) -> Result<Vec<i32>, Failure> {
        let base = ti.datatype1();
        let damaged = || Failure::Error(EarlierError::Damaged(format!("the base {base} of an interface")));
        let mut ids = (0..self.lib.funcs(ti).count())
            .map(|i| self.lib.func_memid(ti, i).ok_or_else(damaged))
            .collect::<Result<Vec<_>, _>>()?;
        if base == -1 {
            return Ok(ids);
        }
        if depth > DEPTH_LIMIT {
            return Err(damaged());
        }
        match self.lib.resolve_hreftype_full(base).ok_or_else(damaged)? {
            ResolvedHreftype::Internal(index) => {
                let ti = self.lib.typeinfo(index).map_err(|_| damaged())?;
                ids.extend(self.member_ids(&ti, depth + 1)?);
            }
            // What `IDispatch` declares is known without reading the library that does.
            ResolvedHreftype::External { imp_info, .. }
                if imp_info.flags() & 0x1_0000 != 0
                    && self.guid(imp_info.guid_offset()) == dispatch_type().type_guid =>
            {
                ids.extend(DISPATCH_IDS);
            }
            ResolvedHreftype::External { .. } => {
                let found = self.external(base, depth + 1)?;
                ids.extend(found.reference.shape.interface.ok_or_else(damaged)?.member_ids);
            }
        }
        Ok(ids)
    }

    /// Whether what an alias stands for is `Variant`, and whether it holds an object.
    fn alias_target(&self, datatype: i32, depth: usize) -> Result<(bool, bool), Failure> {
        let target = self.type_desc(datatype, depth)?;
        Ok(match &target {
            TypeDesc::Simple(vt) => (*vt == VT_VARIANT, matches!(*vt, VT_DISPATCH | VT_UNKNOWN)),
            TypeDesc::Named(NamedType::Class(_) | NamedType::ObjectAlias(_)) => (false, true),
            TypeDesc::Named(NamedType::Imported(t)) => (
                t.kind == ImportedKind::Alias { of_variant: true },
                matches!(t.kind, ImportedKind::Class | ImportedKind::Interface | ImportedKind::DispatchInterface),
            ),
            TypeDesc::Pointer(inner) => (false, self.is_interface(inner)),
            _ => (false, false),
        })
    }

    fn is_interface(&self, ty: &ProjectType) -> bool {
        match ty {
            TypeDesc::Named(NamedType::Class(_)) => true,
            TypeDesc::Named(NamedType::Imported(t)) => {
                matches!(t.kind, ImportedKind::Class | ImportedKind::Interface | ImportedKind::DispatchInterface)
            }
            _ => false,
        }
    }

    fn constants(&self, ti: &TypeInfoEntry<'_>, index: usize) -> Result<Vec<(String, i32)>, EarlierError> {
        self.lib
            .vars(ti)
            .enumerate()
            .map(|(at, var)| {
                let damaged = || EarlierError::Damaged(format!("constant {at} of type {index}"));
                let name = self.name(self.lib.var_name_offset(ti, at).ok_or_else(damaged)?)?;
                let value = match self.lib.const_value(var.offs_value()).ok_or_else(damaged)? {
                    ConstValue::I2(n) => i32::from(n),
                    ConstValue::I4(n) | ConstValue::Int(n) => n,
                    ConstValue::UI1(n) => i32::from(n),
                    _ => return Err(damaged()),
                };
                Ok((name, value))
            })
            .collect()
    }

    fn record(&self, ti: &TypeInfoEntry<'_>, index: usize) -> Result<EarlierKind, EarlierError> {
        let mut fields = Vec::new();
        for (at, var) in self.lib.vars(ti).enumerate() {
            let damaged = || EarlierError::Damaged(format!("field {at} of type {index}"));
            let name = self.name(self.lib.var_name_offset(ti, at).ok_or_else(damaged)?)?;
            match self.type_desc(var.datatype(), 0) {
                Ok(ty) => fields.push((name, ty)),
                Err(Failure::Unresolved(missing)) => return Ok(EarlierKind::BrokenRecord(missing)),
                Err(Failure::Error(error)) => return Err(error),
            }
        }
        Ok(EarlierKind::Record(fields))
    }

    fn implemented(&self, ti: &TypeInfoEntry<'_>) -> Result<Vec<EarlierImplemented>, EarlierError> {
        let mut out = Vec::new();
        for record in self.lib.impl_types(ti) {
            let href = record.reftype();
            let damaged = || EarlierError::Damaged(format!("type reference {href}"));
            let interface = match self.lib.resolve_hreftype_full(href).ok_or_else(damaged)? {
                ResolvedHreftype::Internal(index) => {
                    let found = self.lib.typeinfo(index).map_err(|_| damaged())?;
                    let name = self.name(found.name_offset())?;
                    Some(InterfaceIdentity { id: self.guid(found.guid_offset()), name })
                }
                ResolvedHreftype::External { .. } => match self.external(href, 0) {
                    Ok(found) => Some(InterfaceIdentity { id: found.reference.type_guid, name: found.name }),
                    Err(Failure::Unresolved(_)) => None,
                    Err(Failure::Error(error)) => return Err(error),
                },
            };
            out.push(EarlierImplemented { flags: record.flags() as u16, interface });
        }
        Ok(out)
    }

    fn dispatch(&self, ti: &TypeInfoEntry<'_>, index: usize) -> Result<EarlierDispatch, EarlierError> {
        let version = ti.version();
        let mut found = EarlierDispatch {
            version: (version as u16, (version >> 16) as u16),
            size: ti.cb_size_vft() as u16,
            ..EarlierDispatch::default()
        };
        for (at, func) in self.lib.funcs(ti).enumerate() {
            match self.member(ti, at, &func) {
                Ok(member) => {
                    // A member numbered zero or below had its number chosen for it.
                    let explicit_id = member.id <= 0;
                    found.members.push(EarlierMember { member, explicit_id });
                }
                Err(Failure::Unresolved(_)) => found.broken_reference = true,
                Err(Failure::Error(EarlierError::Damaged(what))) => {
                    return Err(EarlierError::Damaged(format!("member {at} of type {index}: {what}")))
                }
                Err(Failure::Error(error)) => return Err(error),
            }
        }
        Ok(found)
    }

    fn member(&self, ti: &TypeInfoEntry<'_>, at: usize, f: &FuncRecord<'_>) -> Result<Member, Failure> {
        let damaged = |what: &str| Failure::Error(EarlierError::Damaged(what.to_string()));
        let name = self.name(self.lib.func_name_offset(ti, at).ok_or_else(|| damaged("name"))?)?;
        let kind = match f.func_kind() {
            0 => FunctionKind::Virtual,
            1 => FunctionKind::PureVirtual,
            2 => FunctionKind::NonVirtual,
            3 => FunctionKind::Static,
            4 => FunctionKind::Dispatch,
            _ => return Err(damaged("function kind")),
        };
        let invoke = match f.invoke_kind() {
            1 => InvokeKind::Method,
            2 => InvokeKind::PropertyGet,
            4 => InvokeKind::PropertyLet,
            8 => InvokeKind::PropertySet,
            _ => return Err(damaged("invocation kind")),
        };
        let mut params = Vec::new();
        for (i, p) in self.lib.params(f).enumerate() {
            let flags = p.flags() as u16;
            // The value of a property assignment has no name.
            let name = match p.name_offset() {
                -1 => String::new(),
                offset => self.name(offset)?,
            };
            let ty = self.type_desc(p.datatype(), 0)?;
            let default = match flags & PARAMFLAG_FHASDEFAULT {
                0 => None,
                _ => {
                    let offset = f.default_value_offset(i).ok_or_else(|| damaged("default value"))?;
                    let value = default_constant(self.lib, offset).ok_or_else(|| damaged("default value"))?;
                    Some(self.value(value))
                }
            };
            params.push((name, Element { ty, flags, default }));
        }
        Ok(Member {
            name,
            id: self.lib.func_memid(ti, at).ok_or_else(|| damaged("member id"))?,
            kind,
            invoke,
            calling_convention: f.callconv(),
            params,
            optional_params: f.nroargs(),
            vtable_offset: f.vtable_offset() as u16 & !1,
            result: Element { ty: self.type_desc(f.datatype(), 0)?, flags: 0, default: None },
            flags: f.flags() as u16,
            doc_string: f.help_string_offset().and_then(|offset| self.string(offset)),
            help_context: f.help_context().unwrap_or(0) as u32,
        })
    }

    fn value(&self, value: ConstValue<'_>) -> Value {
        let whole = |n: i64| Value::Integer(value.vt(), n);
        match value {
            ConstValue::Empty => Value::Empty,
            ConstValue::Null => Value::Null,
            ConstValue::Void => whole(0),
            ConstValue::I2(n) => whole(n.into()),
            ConstValue::I4(n) | ConstValue::Int(n) | ConstValue::Error(n) | ConstValue::Hresult(n) => whole(n.into()),
            ConstValue::I1(n) => whole(n.into()),
            ConstValue::UI1(n) => whole(n.into()),
            ConstValue::UI2(n) => whole(n.into()),
            ConstValue::UI4(n) | ConstValue::UInt(n) => whole(n.into()),
            ConstValue::I8(n) | ConstValue::Cy(n) => whole(n),
            ConstValue::UI8(n) => whole(n as i64),
            ConstValue::Bool(b) => whole(if b { -1 } else { 0 }),
            ConstValue::Date(days) => Value::Date(days),
            ConstValue::Raw { bits, .. } => whole(bits.into()),
            ConstValue::R4(n) => Value::Single(n),
            ConstValue::R8(n) => Value::Double(n),
            ConstValue::Bstr(bytes) => Value::String(self.text(bytes)),
            ConstValue::NullBstr => Value::String(String::new()),
            ConstValue::Decimal(bytes) => Value::Decimal(bytes.try_into().expect("a decimal has 16 bytes")),
            ConstValue::Filetime(time) => Value::FileTime(time),
            other => unreachable!("every kind of constant is listed, but not {}", other.vt()),
        }
    }
}

fn guid_of(lib: &TypeLib<'_>, offset: i32) -> Guid {
    let bytes = lib.guid(offset).map(|g| g.as_bytes().try_into().expect("a GUID has 16 bytes"));
    Guid(bytes.unwrap_or([0; 16]))
}
