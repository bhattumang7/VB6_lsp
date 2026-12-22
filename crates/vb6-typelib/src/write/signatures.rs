//! The member signatures a class module publishes, from its declarations: parameter and
//! result descriptions, member ids and vtable offsets.

use std::collections::HashMap;

use encoding_rs::Encoding;

use super::members::{as_event, holds_objects, is_object_type, is_variant, variable_accessors, VariableList};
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

/// The bit every id the compiler chooses for a variable or procedure has.
const AUTOMATIC_ID: i32 = 0x4000_0000;
/// Where an id records how deep its interface is, and the depth of a class's default interface.
const DEPTH_MASK: i32 = 0x3f;
const DEPTH: i32 = 3;
/// An event id with this bit set is replaced by the next number.
const UNNUMBERED_EVENT: i32 = 0x1000_0000;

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

/// A module variable of a class, `WithEvents` or not. Only `Public` ones are members of the
/// interface, but every one takes a number.
#[derive(Debug, Clone, PartialEq)]
pub struct VariableDeclaration {
    pub name: String,
    pub visibility: Visibility,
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

/// The ids and table positions that declarations take over from an earlier version, by the
/// index of the declaration.
#[derive(Debug, Default)]
struct Kept {
    /// Where new members of the interface start.
    size: u16,
    variables: HashMap<usize, (i32, u16)>,
    procedures: HashMap<usize, (i32, u16)>,
    events: HashMap<usize, i32>,
}

impl Kept {
    /// The first numbers for new variables and for new procedures: each follows the highest
    /// number among the kept ids that the compiler chose.
    fn first_numbers(&self, variables: &[VariableDeclaration], procedures: &[ProcedureDeclaration]) -> (i32, i32) {
        let chosen = |id: &(i32, u16), attributes: &Attributes| attributes.member_id.is_none().then_some(id.0);
        let ids = self
            .variables
            .iter()
            .filter_map(|(&i, id)| chosen(id, &variables[i].attributes))
            .chain(self.procedures.iter().filter_map(|(&i, id)| chosen(id, &procedures[i].attributes)));
        let (mut for_variables, mut for_procedures) = (0, 0);
        for id in ids.filter(|&id| id >= 0 && id & AUTOMATIC_ID != 0) {
            let next = (id & 0xffff) + 1;
            if (id >> 16) & DEPTH_MASK == DEPTH {
                for_variables = for_variables.max(next);
            }
            if id & (DEPTH << 16) != 0 {
                for_procedures = for_procedures.max(next);
            }
        }
        (for_variables, for_procedures)
    }
}

/// The id of each procedure. The accessors of a property share one: the one an accessor was
/// given (the last declared wins), else the one an accessor keeps from the earlier version,
/// else one numbered from the property declared last. Methods are numbered after the
/// properties, in declaration order; private and friend procedures take numbers like public
/// ones.
fn procedure_ids(procedures: &[ProcedureDeclaration], kept: &Kept, first: i32) -> Vec<i32> {
    let mut properties: Vec<(String, Option<i32>)> = Vec::new();
    for procedure in procedures.iter().filter(|p| is_property(&p.kind)) {
        let name = procedure.name.to_lowercase();
        let given = procedure.attributes.member_id;
        match properties.iter_mut().find(|(n, _)| *n == name) {
            Some((_, id)) => *id = given.or(*id),
            None => properties.push((name, given)),
        }
    }
    for (name, id) in &mut properties {
        let kept_of = |wanted: fn(&ProcedureKind) -> bool| {
            procedures.iter().enumerate().find_map(|(i, p)| {
                let found = p.name.to_lowercase() == *name && wanted(&p.kind);
                found.then(|| kept.procedures.get(&i).map(|k| k.0)).flatten()
            })
        };
        *id = id
            .or_else(|| kept_of(|k| matches!(k, ProcedureKind::PropertyGet(_))))
            .or_else(|| kept_of(|k| matches!(k, ProcedureKind::PropertyLet)))
            .or_else(|| kept_of(|k| matches!(k, ProcedureKind::PropertySet)));
    }
    let mut next = first;
    let mut numbered = |base: i32| {
        next += 1;
        base | (next - 1)
    };
    let shared: Vec<(String, i32)> =
        properties.into_iter().rev().map(|(name, id)| (name, id.unwrap_or_else(|| numbered(PROPERTY_ID)))).collect();
    procedures
        .iter()
        .enumerate()
        .map(|(index, procedure)| {
            procedure.attributes.member_id.unwrap_or_else(|| {
                if is_property(&procedure.kind) {
                    let name = procedure.name.to_lowercase();
                    shared.iter().find(|(n, _)| *n == name).expect("every property was listed").1
                } else {
                    kept.procedures.get(&index).map_or_else(|| numbered(METHOD_ID), |k| k.0)
                }
            })
        })
        .collect()
}

/// The signatures of a class's members. Each list is in declaration order. `variables` are
/// all of the module's variables: one that is not `Public` has no signature, yet the ids of
/// those declared after it count it.
///
/// The vtable holds the public variables first, then the public procedures. A variable takes a
/// slot to read it, one to assign it and, if it can hold an object, one to `Set` it.
pub fn member_signatures(
    variables: &[VariableDeclaration],
    procedures: &[ProcedureDeclaration],
    events: &[EventDeclaration],
) -> Result<Signatures, SignatureError> {
    numbered_signatures(variables, procedures, events, &Kept { size: FIRST_SLOT, ..Kept::default() })
}

fn numbered_signatures(
    variables: &[VariableDeclaration],
    procedures: &[ProcedureDeclaration],
    events: &[EventDeclaration],
    kept: &Kept,
) -> Result<Signatures, SignatureError> {
    let mut out = Signatures::default();
    let mut slot = kept.size.max(FIRST_SLOT);
    let (first_variable, first_procedure) = kept.first_numbers(variables, procedures);

    // Ordinary variables are numbered before `WithEvents` ones.
    let unnumbered = |(i, v): &(usize, &VariableDeclaration)| {
        !v.with_events && v.attributes.member_id.is_none() && !kept.variables.contains_key(i)
    };
    let ordinary = variables.iter().enumerate().filter(unnumbered).count();
    let mut numbers = [first_variable, first_variable + ordinary as i32];
    for (index, variable) in variables.iter().enumerate() {
        let old = kept.variables.get(&index);
        let id = variable.attributes.member_id.or(old.map(|k| k.0)).unwrap_or_else(|| {
            let number = &mut numbers[usize::from(variable.with_events)];
            *number += 1;
            VARIABLE_ID | (*number - 1)
        });
        if variable.visibility != Visibility::Public {
            continue;
        }
        let mut getter = member(&variable.name, id, InvokeKind::PropertyGet, &variable.attributes);
        getter.params = vec![returned(&variable.ty)];
        getter.vtable_offset = old.map_or_else(
            || {
                let free = slot;
                slot += SLOT * if holds_objects(&described(&variable.ty)) { 3 } else { 2 };
                free
            },
            |k| k.1,
        );
        let list = if variable.with_events { &mut out.with_events_variables } else { &mut out.variables };
        list.push(PublicVariable { getter });
    }

    let ids = procedure_ids(procedures, kept, first_procedure);
    for (index, (procedure, id)) in procedures.iter().zip(ids).enumerate() {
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
            signature.vtable_offset = kept.procedures.get(&index).map_or_else(
                || {
                    slot += SLOT;
                    slot - SLOT
                },
                |k| k.1,
            );
        }
        out.procedures.push(Procedure { public, member: signature });
    }

    // An event without an id of its own is numbered after the highest kept id. So is one whose
    // given id lies in the range that stands for "not numbered yet".
    let unnumbered = |id: i32| id >= 0 && id & UNNUMBERED_EVENT != 0;
    let mut number = kept.events.values().copied().filter(|&id| !unnumbered(id)).max().unwrap_or(0).max(0);
    for (index, event) in events.iter().enumerate() {
        check(&event.name, &event.params)?;
        let id = kept
            .events
            .get(&index)
            .copied()
            .or(event.attributes.member_id)
            .filter(|&id| !unnumbered(id))
            .unwrap_or_else(|| {
                number += 1;
                number
            });
        let mut signature = member(&event.name, id, InvokeKind::Method, &event.attributes);
        signature.kind = FunctionKind::Dispatch;
        signature.params = event.params.iter().map(parameter).collect();
        signature.optional_params = optional_count(&event.params);
        out.events.push(signature);
    }
    Ok(out)
}

/// The members a class had in the earlier version of the component.
#[derive(Debug, Clone, PartialEq)]
pub struct EarlierMembers {
    /// The size of the default interface's table of functions, in bytes.
    pub interface_size: u16,
    /// The default interface's functions in the order the library lists them.
    pub interface: Vec<EarlierMember>,
    /// The events, if the class had any.
    pub events: Vec<EarlierMember>,
}

/// The signatures of a class that stays compatible with an earlier version.
#[derive(Debug, Clone, PartialEq)]
pub struct ContinuedSignatures {
    pub signatures: Signatures,
    /// The default interface needs a new minor version.
    pub interface_grown: bool,
    /// The events interface needs a new minor version.
    pub events_grown: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ContinueError {
    Signature(SignatureError),
    Compatibility(CompatibilityError),
}

/// Which declaration publishes a function of the interface.
#[derive(Clone, Copy)]
enum Origin {
    Variable(usize),
    Procedure(usize),
}

/// As [`member_signatures`], for a class whose earlier version had the members `earlier`.
/// A member that continues an earlier one keeps its id and table position; new ones are
/// numbered and placed after all of the earlier ones. `interface` and `event_set` name the
/// two interfaces in an incompatibility, and `same_named` says whether an earlier named type
/// and a current one are the same type.
#[allow(clippy::too_many_arguments)]
pub fn continued_signatures(
    interface: &str,
    event_set: &str,
    variables: &[VariableDeclaration],
    procedures: &[ProcedureDeclaration],
    events: &[EventDeclaration],
    earlier: &EarlierMembers,
    code_page: &'static Encoding,
    same_named: &dyn Fn(&NamedType, &NamedType) -> bool,
) -> Result<ContinuedSignatures, ContinueError> {
    let draft = member_signatures(variables, procedures, events).map_err(ContinueError::Signature)?;

    let mut functions = Vec::new();
    let (mut ordinary, mut with_events) = (draft.variables.iter(), draft.with_events_variables.iter());
    let public = variables.iter().enumerate().filter(|(_, v)| v.visibility == Visibility::Public);
    for (index, variable) in public {
        let (published, list) = match variable.with_events {
            false => (ordinary.next(), VariableList::Ordinary),
            true => (with_events.next(), VariableList::WithEvents),
        };
        let getter = &published.expect("every public variable has a signature").getter;
        let accessors = variable_accessors(getter, list).expect("a signature returns through a pointer");
        let explicit = variable.attributes.member_id.is_some();
        functions.extend(accessors.into_iter().map(|m| (Origin::Variable(index), m, explicit)));
    }
    for (index, (declaration, procedure)) in procedures.iter().zip(&draft.procedures).enumerate() {
        if procedure.public {
            let explicit = declaration.attributes.member_id.is_some();
            functions.push((Origin::Procedure(index), procedure.member.clone(), explicit));
        }
    }
    let current: Vec<CurrentMember> = functions
        .iter()
        .map(|(origin, member, explicit_id)| {
            let source = match origin {
                Origin::Variable(_) => MemberSource::Variable,
                Origin::Procedure(_) => MemberSource::Procedure,
            };
            CurrentMember { member, explicit_id: *explicit_id, source }
        })
        .collect();
    let matched = match_members(interface, MemberSet::Interface, &earlier.interface, &current, code_page, same_named)
        .map_err(ContinueError::Compatibility)?;

    // Earlier events are read from a dispatch interface, so the current ones take that form too.
    let as_published: Vec<Member> = draft.events.iter().map(as_event).collect();
    let current: Vec<CurrentMember> = as_published
        .iter()
        .zip(events)
        .map(|(member, declaration)| {
            let explicit_id = declaration.attributes.member_id.is_some();
            CurrentMember { member, explicit_id, source: MemberSource::Procedure }
        })
        .collect();
    let matched_events = match_members(event_set, MemberSet::Events, &earlier.events, &current, code_page, same_named)
        .map_err(ContinueError::Compatibility)?;

    let mut kept = Kept { size: earlier.interface_size, ..Kept::default() };
    for member in &matched.kept {
        let value = (member.id, member.vtable_offset.expect("an interface member has a position"));
        match functions[member.current].0 {
            Origin::Variable(index) => kept.variables.insert(index, value),
            Origin::Procedure(index) => kept.procedures.insert(index, value),
        };
    }
    kept.events = matched_events.kept.iter().map(|k| (k.current, k.id)).collect();

    Ok(ContinuedSignatures {
        signatures: numbered_signatures(variables, procedures, events, &kept).map_err(ContinueError::Signature)?,
        interface_grown: matched.grown,
        events_grown: matched_events.grown,
    })
}
