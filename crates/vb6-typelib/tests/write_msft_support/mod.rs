//! Calls written by hand, and a complete text listing of a written library.

#![allow(dead_code)]

use msft_typelib::{ConstValue, ResolvedHreftype, TypeDescription, TypeInfoEntry, TypeLib};
use vb6_typelib::write::*;

pub fn guid(n: u128) -> Guid {
    Guid::from_u128(n)
}

pub const WINDOWS_1252: &encoding_rs::Encoding = encoding_rs::WINDOWS_1252;

/// The file of the calls followed by `Save`.
pub fn file(mut calls: Vec<LibraryCall>) -> Vec<u8> {
    calls.push(LibraryCall::Save);
    write_msft(&calls, WINDOWS_1252).unwrap()
}

pub fn fails(mut calls: Vec<LibraryCall>) -> MsftError {
    calls.push(LibraryCall::Save);
    write_msft(&calls, WINDOWS_1252).unwrap_err()
}

pub fn create(name: &str, kind: Kind) -> LibraryCall {
    LibraryCall::CreateType {
        name: name.into(),
        kind,
    }
}

pub fn on(index: usize, call: TypeCall) -> LibraryCall {
    LibraryCall::Type { index, call }
}

pub fn element(ty: LibraryType, flags: u16) -> Element<TypeRef> {
    Element {
        ty,
        flags,
        default: None,
    }
}

pub fn simple(vt: u16) -> LibraryType {
    TypeDesc::Simple(vt)
}

pub fn pointer(ty: LibraryType) -> LibraryType {
    TypeDesc::Pointer(Box::new(ty))
}

pub fn array(ty: LibraryType) -> LibraryType {
    TypeDesc::SafeArray(Box::new(ty))
}

pub fn local(n: usize) -> LibraryType {
    TypeDesc::Named(TypeRef::Local(n))
}

/// A virtual `Sub` without parameters at vtable offset 28.
pub fn sub(id: i32) -> Function {
    Function {
        id,
        kind: FunctionKind::PureVirtual,
        invoke: InvokeKind::Method,
        calling_convention: 4,
        params: vec![],
        optional_params: 0,
        vtable_offset: 28,
        result: element(simple(25), 0),
        flags: 0,
    }
}

pub fn add(ty: usize, index: usize, function: Function, names: &[&str]) -> [LibraryCall; 2] {
    let names = names.iter().map(|n| n.to_string()).collect();
    [
        on(ty, TypeCall::AddFunction { index, function }),
        on(ty, TypeCall::SetFunctionNames { index, names }),
    ]
}

pub fn constant(ty: usize, index: usize, name: &str, value: i32) -> [LibraryCall; 2] {
    let variable = Variable::Constant {
        value: Value::Integer(3, value.into()),
    };
    [
        on(ty, TypeCall::AddVariable { index, variable }),
        on(
            ty,
            TypeCall::SetVariableName {
                index,
                name: name.into(),
            },
        ),
    ]
}

pub fn field(ty: usize, index: usize, name: &str, field: LibraryType) -> [LibraryCall; 2] {
    [
        on(
            ty,
            TypeCall::AddVariable {
                index,
                variable: Variable::Field { ty: field },
            },
        ),
        on(
            ty,
            TypeCall::SetVariableName {
                index,
                name: name.into(),
            },
        ),
    ]
}

pub fn value_text(value: &ConstValue<'_>) -> String {
    let shown = match value {
        ConstValue::Bstr(bytes) => format!("{:?}", String::from_utf8_lossy(bytes)),
        other => other.to_string(),
    };
    format!("{}:{shown}", value.vt())
}

fn reference(lib: &TypeLib<'_>, href: i32) -> String {
    match lib.resolve_hreftype_full(href).unwrap() {
        ResolvedHreftype::Internal(index) => {
            let ti = lib.typeinfo(index).unwrap();
            format!("<{}>", lib.name(ti.name_offset()).unwrap())
        }
        ResolvedHreftype::External { imp_info, imp_file } => {
            let file = imp_file.unwrap();
            format!(
                "<{} {}.{} {} {} {:08x}>",
                file.filename().unwrap(),
                file.major_version(),
                file.minor_version(),
                lib.guid(file.guid_offset()).unwrap(),
                lib.guid(imp_info.guid_offset()).unwrap(),
                imp_info.flags(),
            )
        }
    }
}

pub fn type_text(lib: &TypeLib<'_>, datatype: i32) -> String {
    match lib.type_description(datatype).unwrap() {
        TypeDescription::Base(vt) => vt.to_string(),
        TypeDescription::Pointer(inner) => format!("*{}", type_text(lib, inner)),
        TypeDescription::SafeArray(inner) => format!("[]{}", type_text(lib, inner)),
        TypeDescription::UserDefined(href) => reference(lib, href),
        TypeDescription::CArray(array) => {
            let bounds: Vec<String> = (0..usize::from(array.num_dims()))
                .map(|i| array.bound(i).unwrap())
                .map(|b| format!("{}@{}", b.count(), b.lower_bound()))
                .collect();
            format!(
                "{}[{}]",
                type_text(lib, array.element_type()),
                bounds.join(",")
            )
        }
    }
}

fn custom(lib: &TypeLib<'_>, offset: i32) -> String {
    if offset < 0 {
        return String::new();
    }
    lib.cust_data(offset)
        .map(|entry| {
            let (id, value) = lib.resolve_cust_data_entry(&entry).unwrap();
            format!(" [{id}={}]", value_text(&value))
        })
        .collect()
}

fn text(lib: &TypeLib<'_>, offset: i32) -> String {
    if offset < 0 {
        "-".into()
    } else {
        format!("{:?}", lib.string(offset).unwrap())
    }
}

fn guid_text(lib: &TypeLib<'_>, offset: i32) -> String {
    lib.guid(offset).map_or("-".into(), |g| g.to_string())
}

fn name_text<'a>(lib: &TypeLib<'a>, offset: i32) -> &'a str {
    lib.name(offset).unwrap_or("-")
}

fn type_lines(lib: &TypeLib<'_>, index: usize, ti: &TypeInfoEntry<'_>, out: &mut Vec<String>) {
    out.push(format!(
        "type {index} {:?} {} guid={} ver={}.{} flags={:x} doc={} ctx={} size={} vft={} align={}{}",
        ti.typekind(),
        name_text(lib, ti.name_offset()),
        guid_text(lib, ti.guid_offset()),
        ti.version() & 0xffff,
        ti.version() >> 16,
        ti.flags(),
        text(lib, ti.docstring_offset()),
        ti.helpcontext(),
        ti.size(),
        ti.cb_size_vft(),
        (ti.typekind_raw() >> 11) & 0x1f,
        custom(lib, ti.cust_data_offset()),
    ));
    match ti.typekind() {
        msft_typelib::TypeKind::CoClass => {
            for record in lib
                .impl_types(ti)
                .take(usize::try_from(ti.cimpltypes()).unwrap())
            {
                out.push(format!(
                    "  implements {} {}",
                    reference(lib, record.reftype()),
                    record.flags()
                ));
            }
        }
        msft_typelib::TypeKind::Alias => {
            out.push(format!("  alias {}", type_text(lib, ti.datatype1())))
        }
        // A dispatch interface counts `IDispatch` as its base without recording it.
        _ if ti.cimpltypes() > 0 && ti.datatype1() == -1 => out.push("  dispatch base".into()),
        _ if ti.cimpltypes() > 0 => out.push(format!(
            "  base {} inherits {}+{}",
            reference(lib, ti.datatype1()),
            ti.datatype2() >> 16,
            ti.datatype2() & 0xffff,
        )),
        _ => {}
    }
    for (i, func) in lib.funcs(ti).enumerate() {
        let params: Vec<String> = lib
            .params(&func)
            .enumerate()
            .map(|(p, param)| {
                let default = match func.default_value_offset(p) {
                    Some(offset) if param.flags() & 0x20 != 0 => {
                        format!("={}", value_text(&lib.const_value(offset).unwrap()))
                    }
                    _ => String::new(),
                };
                format!(
                    "{}:{}/{:x}{default}",
                    name_text(lib, param.name_offset()),
                    type_text(lib, param.datatype()),
                    param.flags()
                )
            })
            .collect();
        out.push(format!(
            "  func {:#x} {} kind={} invoke={} cc={} flags={:x} slot={} ({}) opt={} -> {} doc={} ctx={}",
            lib.func_memid(ti, i).unwrap(),
            lib.func_name(ti, i).unwrap_or("-"),
            func.func_kind(),
            func.invoke_kind(),
            func.callconv(),
            func.flags(),
            func.vtable_offset() & !1,
            params.join(", "),
            func.nroargs(),
            type_text(lib, func.datatype()),
            func.help_string_offset().map_or("-".into(), |o| text(lib, o)),
            func.help_context().unwrap_or(0),
        ));
    }
    for (i, var) in lib.vars(ti).enumerate() {
        let value = if var.varkind() == 2 {
            value_text(&lib.const_value(var.offs_value()).unwrap())
        } else {
            format!("at {}", var.offs_value())
        };
        out.push(format!(
            "  var {:#x} {} {} kind={} flags={:x} {value} doc={}",
            lib.var_memid(ti, i).unwrap(),
            lib.var_name(ti, i).unwrap_or("-"),
            type_text(lib, var.datatype()),
            var.varkind(),
            var.flags(),
            var.help_string_offset()
                .map_or("-".into(), |o| text(lib, o)),
        ));
    }
}

/// Everything a reader finds in the file.
pub fn listing(data: &[u8]) -> Vec<String> {
    let lib = TypeLib::parse(data).unwrap();
    let mut out = vec![format!(
        "library {} guid={} ver={}.{} lcid={:#x}/{:#x} sys={:#x} flags={:x} doc={} ctx={} file={}{}",
        lib.lib_name().unwrap_or("-"),
        guid_text(&lib, lib.lib_guid_offset()),
        lib.version_major(),
        lib.version_minor(),
        lib.lcid(),
        lib.lcid2(),
        lib.varflags(),
        lib.flags(),
        text(&lib, lib.helpstring_offset()),
        lib.helpcontext(),
        text(&lib, lib.helpfile_offset()),
        custom(&lib, lib.custom_data_offset()),
    )];
    for index in 0..lib.typeinfo_count() {
        type_lines(&lib, index, &lib.typeinfo(index).unwrap(), &mut out);
    }
    out
}

/// The listing of the types only.
pub fn types(calls: Vec<LibraryCall>) -> Vec<String> {
    listing(&file(calls)).split_off(1)
}
