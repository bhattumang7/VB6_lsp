//! The member signatures a class module publishes, from its declarations: parameter and
//! result descriptions, member ids and vtable offsets.

use super::members::{holds_objects, is_object_type, is_variant};
use super::*;

const PARAMFLAG_FIN: u16 = 0x1;
const PARAMFLAG_FOUT: u16 = 0x2;
const PARAMFLAG_FRETVAL: u16 = 0x8;
const PARAMFLAG_FOPT: u16 = 0x10;
const PARAMFLAG_FHASDEFAULT: u16 = 0x20;
/// The `VB_MemberFlags` bits that are published: bindable, request edit, display bind, default
/// bind, hidden, user interface default, not browsable and immediate bind.
const PUBLISHED_MEMBER_FLAGS: u16 = 0x4 | 0x8 | 0x10 | 0x20 | 0x40 | 0x200 | 0x400 | 0x1000;
const CC_STDCALL: u8 = 4;
const VT_HRESULT: u16 = 25;

/// The first slot after those of `IDispatch`.
const FIRST_SLOT: u16 = 28;
const SLOT: u16 = 4;

const METHOD_ID: i32 = 0x6003_0000;
const PROPERTY_ID: i32 = 0x6803_0000;
const VARIABLE_ID: i32 = 0x4003_0000;

/// The most parameters a procedure of a class can declare.
const MAX_PARAMETERS: usize = 59;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Visibility {
    Public,
    Friend,
    Private,
}

#[derive(Debug, Clone, PartialEq)]
pub enum ProcedureKind {
    Sub,
    /// With the declared result type.
    Function(ProjectType),
    PropertyGet(ProjectType),
    PropertyLet,
    PropertySet,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Passing {
    ByRef,
    ByVal,
}

/// A declared parameter. `ty` is the declared type: a class is named as itself and an array is
/// a `SafeArray` of its element type.
#[derive(Debug, Clone, PartialEq)]
pub struct Parameter {
    pub name: String,
    pub ty: ProjectType,
    pub passing: Passing,
    pub optional: bool,
    /// Only an `Optional` parameter has one.
    pub default: Option<Value>,
    /// `ParamArray`; `ty` is then an array of `Variant`.
    pub param_array: bool,
}

/// What the `Attribute` lines of a member set.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Attributes {
    /// `VB_UserMemId` / `VB_VarUserMemId`.
    pub member_id: Option<i32>,
    /// `VB_MemberFlags` / `VB_VarMemberFlags`, as a number.
    pub member_flags: u16,
    /// `VB_Description` / `VB_VarDescription`.
    pub description: Option<String>,
    /// `VB_HelpID` / `VB_VarHelpID`.
    pub help_context: u32,
}

#[derive(Debug, Clone, PartialEq)]
pub struct ProcedureDeclaration {
    pub name: String,
    pub kind: ProcedureKind,
    pub visibility: Visibility,
    pub params: Vec<Parameter>,
    pub attributes: Attributes,
}

/// A `Public` variable, `WithEvents` or not.
#[derive(Debug, Clone, PartialEq)]
pub struct VariableDeclaration {
    pub name: String,
    pub ty: ProjectType,
    pub with_events: bool,
    pub attributes: Attributes,
}

#[derive(Debug, Clone, PartialEq)]
pub struct EventDeclaration {
    pub name: String,
    pub params: Vec<Parameter>,
    pub attributes: Attributes,
}

/// The members of a class, as [`Class`] takes them.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Signatures {
    pub variables: Vec<PublicVariable>,
    pub with_events_variables: Vec<PublicVariable>,
    pub procedures: Vec<Procedure>,
    pub events: Vec<Member>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum SignatureError {
    /// The named procedure or event declares more parameters than a class member can have.
    TooManyParameters(String),
    /// The `ParamArray` of the named member is not an array of `Variant`.
    ParamArrayNotVariant(String),
}

/// The type as a signature carries it: an object is held through a pointer.
fn described(ty: &ProjectType) -> ProjectType {
    match ty {
        TypeDesc::Named(name) if is_object_type(name) => TypeDesc::Pointer(Box::new(ty.clone())),
        TypeDesc::SafeArray(element) => TypeDesc::SafeArray(Box::new(described(element))),
        other => other.clone(),
    }
}

fn pointer(ty: ProjectType) -> ProjectType {
    TypeDesc::Pointer(Box::new(ty))
}

fn parameter(parameter: &Parameter) -> (String, Element<NamedType>) {
    let mut ty = described(&parameter.ty);
    let mut flags = PARAMFLAG_FIN;
    if parameter.passing == Passing::ByRef || parameter.param_array {
        ty = pointer(ty);
        flags |= PARAMFLAG_FOUT;
    }
    if parameter.optional {
        flags |= PARAMFLAG_FOPT;
    }
    if parameter.default.is_some() {
        flags |= PARAMFLAG_FHASDEFAULT;
    }
    (parameter.name.clone(), Element { ty, flags, default: parameter.default.clone() })
}

/// The result of a `Function` or `Property Get`: a last parameter without a name.
fn returned(ty: &ProjectType) -> (String, Element<NamedType>) {
    let element = Element { ty: pointer(described(ty)), flags: PARAMFLAG_FOUT | PARAMFLAG_FRETVAL, default: None };
    (String::new(), element)
}

/// -1 for a `ParamArray`, else the number of trailing `Optional` `Variant` parameters that have
/// no default.
fn optional_count(params: &[Parameter]) -> i16 {
    let mut count = 0;
    for parameter in params {
        if parameter.param_array {
            return -1;
        }
        if parameter.optional {
            count = if parameter.default.is_none() && is_variant(&parameter.ty) { count + 1 } else { 0 };
        }
    }
    count
}

fn check(name: &str, params: &[Parameter]) -> Result<(), SignatureError> {
    if params.len() > MAX_PARAMETERS {
        return Err(SignatureError::TooManyParameters(name.into()));
    }
    let variants = |ty: &ProjectType| matches!(ty, TypeDesc::SafeArray(element) if is_variant(element));
    if params.iter().any(|p| p.param_array && !variants(&p.ty)) {
        return Err(SignatureError::ParamArrayNotVariant(name.into()));
    }
    Ok(())
}

fn member(name: &str, id: i32, invoke: InvokeKind, attributes: &Attributes) -> Member {
    Member {
        name: name.into(),
        id,
        kind: FunctionKind::PureVirtual,
        invoke,
        calling_convention: CC_STDCALL,
        params: Vec::new(),
        optional_params: 0,
        vtable_offset: 0,
        result: Element { ty: TypeDesc::Simple(VT_HRESULT), flags: 0, default: None },
        flags: attributes.member_flags & PUBLISHED_MEMBER_FLAGS,
        doc_string: attributes.description.clone(),
        help_context: attributes.help_context,
    }
}

fn is_property(kind: &ProcedureKind) -> bool {
    !matches!(kind, ProcedureKind::Sub | ProcedureKind::Function(_))
}

/// The id of each procedure. The accessors of a property share one: the one an accessor was
/// given (the last declared wins), else one numbered from the property declared last. Methods
/// are numbered after the properties, in declaration order; private and friend procedures
/// take numbers like public ones.
fn procedure_ids(procedures: &[ProcedureDeclaration]) -> Vec<i32> {
    let mut properties: Vec<(String, Option<i32>)> = Vec::new();
    for procedure in procedures.iter().filter(|p| is_property(&p.kind)) {
        let name = procedure.name.to_lowercase();
        let given = procedure.attributes.member_id;
        match properties.iter_mut().find(|(n, _)| *n == name) {
            Some((_, id)) => *id = given.or(*id),
            None => properties.push((name, given)),
        }
    }
    let mut next = 0;
    let mut numbered = |base: i32| {
        next += 1;
        base | (next - 1)
    };
    let shared: Vec<(String, i32)> =
        properties.into_iter().rev().map(|(name, id)| (name, id.unwrap_or_else(|| numbered(PROPERTY_ID)))).collect();
    procedures
        .iter()
        .map(|procedure| {
            procedure.attributes.member_id.unwrap_or_else(|| {
                if is_property(&procedure.kind) {
                    let name = procedure.name.to_lowercase();
                    shared.iter().find(|(n, _)| *n == name).expect("every property was listed").1
                } else {
                    numbered(METHOD_ID)
                }
            })
        })
        .collect()
}

/// The signatures of a class's members. Each list is in declaration order.
///
/// The vtable holds the public variables first, then the public procedures. A variable takes a
/// slot to read it, one to assign it and, if it can hold an object, one to `Set` it.
pub fn member_signatures(
    variables: &[VariableDeclaration],
    procedures: &[ProcedureDeclaration],
    events: &[EventDeclaration],
) -> Result<Signatures, SignatureError> {
    let mut out = Signatures::default();
    let mut slot = FIRST_SLOT;

    // Ordinary variables are numbered before `WithEvents` ones.
    let ordinary = variables.iter().filter(|v| !v.with_events && v.attributes.member_id.is_none()).count();
    let mut numbers = [0, ordinary as i32];
    for variable in variables {
        let id = variable.attributes.member_id.unwrap_or_else(|| {
            let number = &mut numbers[usize::from(variable.with_events)];
            *number += 1;
            VARIABLE_ID | (*number - 1)
        });
        let mut getter = member(&variable.name, id, InvokeKind::PropertyGet, &variable.attributes);
        getter.params = vec![returned(&variable.ty)];
        getter.vtable_offset = slot;
        slot += SLOT * if holds_objects(&described(&variable.ty)) { 3 } else { 2 };
        let list = if variable.with_events { &mut out.with_events_variables } else { &mut out.variables };
        list.push(PublicVariable { getter });
    }

    for (procedure, id) in procedures.iter().zip(procedure_ids(procedures)) {
        check(&procedure.name, &procedure.params)?;
        let (invoke, result) = match &procedure.kind {
            ProcedureKind::Sub => (InvokeKind::Method, None),
            ProcedureKind::Function(ty) => (InvokeKind::Method, Some(ty)),
            ProcedureKind::PropertyGet(ty) => (InvokeKind::PropertyGet, Some(ty)),
            ProcedureKind::PropertyLet => (InvokeKind::PropertyLet, None),
            ProcedureKind::PropertySet => (InvokeKind::PropertySet, None),
        };
        let mut signature = member(&procedure.name, id, invoke, &procedure.attributes);
        signature.params = procedure.params.iter().map(parameter).chain(result.map(returned)).collect();
        signature.optional_params = optional_count(&procedure.params);
        let public = procedure.visibility == Visibility::Public;
        if public {
            signature.vtable_offset = slot;
            slot += SLOT;
        }
        out.procedures.push(Procedure { public, member: signature });
    }

    if events.iter().any(|e| e.attributes.member_id.is_some()) {
        unimplemented!("number the events of a class where one was given its member id");
    }
    for (number, event) in (1..).zip(events) {
        check(&event.name, &event.params)?;
        let mut signature = member(&event.name, number, InvokeKind::Method, &event.attributes);
        signature.kind = FunctionKind::Dispatch;
        signature.params = event.params.iter().map(parameter).collect();
        signature.optional_params = optional_count(&event.params);
        out.events.push(signature);
    }
    Ok(out)
}
