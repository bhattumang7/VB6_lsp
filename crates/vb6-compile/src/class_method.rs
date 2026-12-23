//! What a procedure of a class adds to the class: its stub, its places in the class's function
//! tables and, when it is `Public`, its description.

use std::collections::BTreeMap;

use vb6_image::{Body, Method, ProcCode, Record, Ref};
use vb6_typelib::write::{
    member_signatures, Attributes, NamedType, Parameter, Passing, ProcedureDeclaration,
    ProcedureKind as DeclaredKind, ProjectType, SignatureError, TypeDesc, Value,
    VariableDeclaration, Visibility,
};

use crate::optional_default::optional_variants;

use crate::public_variable::{PublicMember, PublicType, CREATING, DISPATCH};
use crate::stubs::decorated_name;
use crate::ProcedureKind;

/// The first entry of a class's function table after those every object has.
const FIRST_SLOT: u16 = 0x1C;
const SLOT: u16 = 4;
/// The length of a method stub record.
const STUB_LEN: u32 = 25;
/// Where in a stub record the function table of the class points.
const TABLE_ENTRY: u32 = 11;
/// Where in a stub record an event sink points.
const SINK_ENTRY: u32 = 4;
/// What the stub of a handler of the class's own events takes from the object it is given.
const HANDLER_ADJUSTMENT: u16 = 0xFFFF;
/// Where the type elements of a description start.
const ELEMENTS: usize = 0x20;
/// The element of the status every `Public` method returns.
const STATUS_ELEMENT: u8 = 0x1E;
/// The flag of a type element that is passed by reference.
const BY_REFERENCE: u8 = 0x20;
/// The flag of an array's type element.
const ARRAY: u8 = 0x40;
/// The flag of an `Optional` parameter's type element.
const OPTIONAL: u8 = 0x80;
/// The flag of a `Public` method, in the word holding its place in the function table.
const PUBLIC: u16 = 1;

/// An event every class has.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ClassEvent {
    Initialize,
    Terminate,
}

/// Whether a parameter takes one value, an array, or the rest of the arguments.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ParameterShape {
    Single,
    /// `a() As Long`, which is passed by reference.
    Array,
    /// `ParamArray a() As Variant`, the last parameter of its procedure.
    ParamArray,
}

/// A parameter of a class's procedure.
#[derive(Debug, Clone, PartialEq)]
pub struct MethodParameter {
    pub name: String,
    /// The type of the value, or of each element of an array.
    pub ty: PublicType,
    pub shape: ParameterShape,
    /// The `Enum` or class of the project `ty` comes from.
    pub named: Option<NamedType>,
    pub by_value: bool,
    pub optional: bool,
    /// Only an `Optional` parameter has one.
    pub default: Option<Value>,
}

/// A procedure of a class that is `Public` or `Private`.
#[derive(Debug, Clone, PartialEq)]
pub struct ClassProcedure {
    pub name: String,
    pub public: bool,
    /// Set for `Class_Initialize` and `Class_Terminate`.
    pub handles: Option<ClassEvent>,
    pub kind: ProcedureKind,
    /// What a `Function` or `Property Get` returns.
    pub result: Option<PublicType>,
    /// The `Enum` or class of the project `result` comes from.
    pub result_named: Option<NamedType>,
    pub parameters: Vec<MethodParameter>,
}

/// The number a procedure is known by, and its place in the class's function table.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct MethodPlace {
    pub id: i32,
    pub slot: u16,
}

fn visibility(public: bool) -> Visibility {
    if public {
        Visibility::Public
    } else {
        Visibility::Private
    }
}

/// The places of `subs`, which are all the procedures of a class in declaration order.
/// `variables` are its `Public` variables, whose functions come first in the table. The
/// `Public` procedures follow them, and the others come last.
pub fn method_places(
    variables: &[PublicMember],
    subs: &[ClassProcedure],
) -> Result<Vec<MethodPlace>, SignatureError> {
    let variables: Vec<(&str, u16)> = variables
        .iter()
        .map(|member| (member.name.as_str(), member.ty.automation))
        .collect();
    places_after(&variables, subs)
}

/// [`method_places`] with each `Public` variable given by its name and automation type.
pub(crate) fn places_after(
    variables: &[(&str, u16)],
    subs: &[ClassProcedure],
) -> Result<Vec<MethodPlace>, SignatureError> {
    let variables: Vec<VariableDeclaration> = variables
        .iter()
        .map(|&(name, automation)| VariableDeclaration {
            name: name.to_owned(),
            visibility: Visibility::Public,
            // `As New` changes how a variable is made, not the functions it has.
            ty: TypeDesc::Simple(match automation {
                CREATING => DISPATCH,
                automation => automation,
            }),
            with_events: false,
            attributes: Attributes::default(),
        })
        .collect();
    let procedures: Vec<ProcedureDeclaration> = subs.iter().map(procedure_declaration).collect();
    let signatures = member_signatures(&variables, &procedures, &[])?;
    let variable_slots: u16 = variables
        .iter()
        .map(|variable| match variable.ty {
            TypeDesc::Simple(DISPATCH | 12) => 3 * SLOT,
            _ => 2 * SLOT,
        })
        .sum();
    let public = subs.iter().filter(|sub| sub.public).count() as u16;
    let mut private = FIRST_SLOT + variable_slots + SLOT * public;
    Ok(subs
        .iter()
        .zip(&signatures.procedures)
        .map(|(sub, signature)| {
            let slot = if sub.public {
                signature.member.vtable_offset
            } else {
                private += SLOT;
                private - SLOT
            };
            MethodPlace { id: signature.member.id, slot }
        })
        .collect())
}

/// `sub` as the class's type library declares it.
pub(crate) fn procedure_declaration(sub: &ClassProcedure) -> ProcedureDeclaration {
    ProcedureDeclaration {
        name: sub.name.clone(),
        kind: declared_kind(sub),
        visibility: visibility(sub.public),
        params: sub.parameters.iter().map(|parameter| declared(parameter, sub.public)).collect(),
        attributes: Attributes::default(),
    }
}

fn declared_kind(sub: &ClassProcedure) -> DeclaredKind {
    let result = || {
        let ty = sub.result.expect("a result for what returns one");
        declared_type(ty, sub.result_named.as_ref(), sub.public)
    };
    match sub.kind {
        ProcedureKind::Sub => DeclaredKind::Sub,
        ProcedureKind::Function => DeclaredKind::Function(result()),
        ProcedureKind::PropertyGet => DeclaredKind::PropertyGet(result()),
        ProcedureKind::PropertyLet => DeclaredKind::PropertyLet,
        ProcedureKind::PropertySet => DeclaredKind::PropertySet,
    }
}

/// How a description says a procedure is called: as a method, or as one of the accessors of
/// a property.
fn call_kind(kind: ProcedureKind) -> u8 {
    match kind {
        ProcedureKind::Sub | ProcedureKind::Function => 0,
        ProcedureKind::PropertyGet => 1,
        ProcedureKind::PropertyLet => 2,
        ProcedureKind::PropertySet => 3,
    }
}

/// A type by its name where it has one and other programs see it.
fn declared_type(ty: PublicType, named: Option<&NamedType>, public: bool) -> ProjectType {
    match named {
        Some(named) if public => TypeDesc::Named(named.clone()),
        _ => TypeDesc::Simple(ty.automation),
    }
}

fn declared(parameter: &MethodParameter, public: bool) -> Parameter {
    let ty = declared_type(parameter.ty, parameter.named.as_ref(), public);
    Parameter {
        name: parameter.name.clone(),
        ty: match parameter.shape {
            ParameterShape::Single => ty,
            ParameterShape::Array | ParameterShape::ParamArray => TypeDesc::SafeArray(Box::new(ty)),
        },
        passing: if parameter.by_value { Passing::ByVal } else { Passing::ByRef },
        optional: parameter.optional,
        default: parameter.default.clone(),
        param_array: parameter.shape == ParameterShape::ParamArray,
    }
}

/// The description of `sub`, which only a `Public` one has. `names` are the records holding
/// the names of its parameters, and are not looked at for one that is not `Public`.
/// `object_info` gives the object information of a class of the project by its name. The
/// description has no constants; those of the defaults are [`crate::default_constants`].
///
/// # Panics
///
/// If there is not one name for each parameter, or there are more parameters than a class
/// member can have, the result counting as one.
pub fn method_description(
    sub: &ClassProcedure,
    place: MethodPlace,
    names: &[Ref],
    object_info: &dyn Fn(&str) -> Ref,
) -> Option<Method> {
    if !sub.public {
        return None;
    }
    assert_eq!(names.len(), sub.parameters.len(), "one name per parameter");
    // The result is passed as one more parameter, after the others and without a name.
    let count = sub.parameters.len() + usize::from(sub.result.is_some());
    let count = u8::try_from(count).ok().filter(|&count| count < 0x40);
    let count = count.expect("the places of the members were found");
    let mut data = vec![0; ELEMENTS];
    data[0] = count << 2 | call_kind(sub.kind);
    data[1] = optional_variants(&sub.parameters) << 2 | u8::from(sub.result.is_some());
    data[2..4].copy_from_slice(&(place.slot | PUBLIC).to_le_bytes());
    data[4..6].copy_from_slice(&u16::MAX.to_le_bytes());
    data[0x0C..0x10].copy_from_slice(&place.id.to_le_bytes());
    data.push(STATUS_ELEMENT);
    let mut element_links = BTreeMap::new();
    let class = |named: &Option<NamedType>| match named {
        Some(NamedType::Class(name)) => Some(object_info(name)),
        _ => None,
    };
    for parameter in &sub.parameters {
        let link = push_element(parameter, class(&parameter.named), &mut data);
        element_links.extend(link);
    }
    if let Some(result) = sub.result {
        // The result is passed by reference.
        let element = result.element | BY_REFERENCE;
        let link = push_type(element, false, class(&sub.result_named), &mut data);
        element_links.extend(link);
    }
    Some(Method {
        data,
        constants: None,
        parameters: names
            .iter()
            .copied()
            .map(Some)
            .chain(sub.result.map(|_| None))
            .collect(),
        link_14: None,
        link_18: None,
        element_links,
    })
}

/// Adds the type element of `parameter` to a description, and says where it points to the
/// parameter's class.
fn push_element(
    parameter: &MethodParameter,
    class: Option<Ref>,
    data: &mut Vec<u8>,
) -> Option<(u32, Ref)> {
    let reference = if parameter.by_value { 0 } else { BY_REFERENCE };
    let optional = if parameter.optional { OPTIONAL } else { 0 };
    let element = parameter.ty.element | reference | optional;
    push_type(element, parameter.shape != ParameterShape::Single, class, data)
}

/// Adds a type element, of an array or not, with what follows it.
fn push_type(
    element: u8,
    array: bool,
    class: Option<Ref>,
    data: &mut Vec<u8>,
) -> Option<(u32, Ref)> {
    let at = data.len();
    data.push(if array { element | ARRAY } else { element });
    if array {
        // The number of dimensions, none being declared, is the next word of the
        // description that starts after the element.
        let dimensions = (at + 2) & !1;
        data.resize(dimensions + 2, 0);
    }
    class.map(|class| {
        // The pointer to the class is the next doubleword after the element and, for an
        // array, its number of dimensions.
        let pointer = (at + if array { 6 } else { 4 }) & !3;
        data.resize(pointer + 4, 0);
        (pointer as u32, class)
    })
}

/// The stub record of `sub`, registered under its decorated name. `module` and `spelled` are
/// the names of the class and of the procedure in the project's code page.
pub fn method_stub(
    module: &[u8],
    spelled: &[u8],
    sub: &ClassProcedure,
    code: ProcCode,
) -> Record {
    let name = decorated_name(module, spelled, sub.kind);
    let adjustment = if sub.handles.is_some() { HANDLER_ADJUSTMENT } else { 0 };
    Record { name: Some(name), body: Body::MethodStub { len: STUB_LEN, proc: code, slot: adjustment } }
}

/// The function table entry for the procedure whose stub is the record at `stub`.
pub fn table_entry(stub: Ref) -> Ref {
    Ref { offset: TABLE_ENTRY, ..stub }
}

/// The event sink entry for the handler whose stub is the record at `stub`.
pub fn sink_entry(stub: Ref) -> Ref {
    Ref { offset: SINK_ENTRY, ..stub }
}
