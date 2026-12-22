//! Binary compatibility of the members of one interface or event set.
//!
//! A member of the earlier version is continued by the public member with the same name and, in
//! an interface, the same kind. It passes its identifier and table position on to it. The first
//! member that cannot be continued ends a command-line build.

use encoding_rs::Encoding;
use std::collections::HashSet;

use super::compat::{CompatibilityError, Incompatibility};
use super::names::same_identifier;
use super::project::*;

const PARAMFLAG_FLCID: u16 = 0x4;
const PARAMFLAG_FRETVAL: u16 = 0x8;
const PARAMFLAG_FOPT: u16 = 0x10;
const PARAMFLAG_FHASDEFAULT: u16 = 0x20;
const FUNCFLAG_FRESTRICTED: u16 = 0x1;
const VT_I4: u16 = 3;
const VT_DISPATCH: u16 = 9;
const VT_INT: u16 = 22;

/// A function of the earlier version's interface or event set.
#[derive(Debug, Clone, PartialEq)]
pub struct EarlierMember {
    pub member: Member,
    /// Its identifier was chosen with `VB_UserMemId`.
    pub explicit_id: bool,
}

/// What publishes a member of the current project.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MemberSource {
    Procedure,
    /// An accessor of a `Public` variable.
    Variable,
}

/// A public member of the current project.
#[derive(Debug, Clone, Copy)]
pub struct CurrentMember<'a> {
    /// Its identifier only counts when `explicit_id` is set; its table position never does.
    pub member: &'a Member,
    pub explicit_id: bool,
    pub source: MemberSource,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MemberSet {
    Interface,
    Events,
}

/// How two declarations of a member differ. Parameters are numbered from zero.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MemberDifference {
    ParameterCount,
    ParamArray,
    ReturnType,
    Passing(usize),
    Optional(usize),
    HasDefault(usize),
    ParameterType(usize),
    DefaultValue(usize),
}

/// What a current member takes over from the earlier version.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct KeptMember {
    /// Index among the current members.
    pub current: usize,
    pub id: i32,
    /// Events have no table position.
    pub vtable_offset: Option<u16>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MemberMatching {
    /// In the earlier version's order. A variable is listed once, at its read accessor.
    pub kept: Vec<KeptMember>,
    /// The counts of members differ from the earlier version's, which calls for a new minor
    /// version of the interface.
    pub grown: bool,
}

impl MemberMatching {
    /// The version of the interface that continues one of version `earlier`.
    pub fn interface_version(&self, earlier: (u16, u16)) -> (u16, u16) {
        (earlier.0, earlier.1.wrapping_add(u16::from(self.grown)))
    }
}

/// Matches the members of the earlier `owner` with the current ones. `same_named` says whether
/// an earlier named type and a current one are the same type.
pub fn match_members(
    owner: &str,
    set: MemberSet,
    earlier: &[EarlierMember],
    current: &[CurrentMember],
    code_page: &'static Encoding,
    same_named: &dyn Fn(&NamedType, &NamedType) -> bool,
) -> Result<MemberMatching, CompatibilityError> {
    let mut kept = Vec::new();
    let mut taken: HashSet<i32> = current.iter().filter(|c| c.explicit_id).map(|c| c.member.id).collect();
    let (mut others, mut variable_getters) = (0usize, 0usize);

    for old in earlier.iter().filter(|old| old.member.flags & FUNCFLAG_FRESTRICTED == 0) {
        let invoke = old.member.invoke;
        let found = current.iter().position(|c| {
            same_identifier(&c.member.name, &old.member.name, code_page) && (set == MemberSet::Events || c.member.invoke == invoke)
        });
        let broken = |what: fn(String, String, InvokeKind) -> Incompatibility| {
            Err(CompatibilityError::Incompatible(what(owner.to_string(), old.member.name.clone(), invoke)))
        };
        let Some(index) = found else {
            others += 1;
            // A missing writer passes when its identifier still belongs to some member.
            if invoke != InvokeKind::PropertyGet && taken.contains(&old.member.id) {
                continue;
            }
            return broken(|owner, member, invoke| Incompatibility::MissingMember { owner, member, invoke });
        };
        let new = &current[index];
        let variable = new.source == MemberSource::Variable;
        if !variable {
            others += 1;
        } else if invoke == InvokeKind::PropertyGet {
            variable_getters += 1;
        }

        if (old.explicit_id || new.explicit_id) && !(new.explicit_id && new.member.id == old.member.id) {
            return broken(|owner, member, invoke| Incompatibility::MemberIdChanged { owner, member, invoke });
        }
        if let Some(difference) = difference(&old.member, new.member, same_named) {
            return Err(CompatibilityError::Incompatible(Incompatibility::MemberChanged {
                owner: owner.to_string(),
                member: old.member.name.clone(),
                invoke,
                difference,
            }));
        }
        if set == MemberSet::Events && old.member.id >= 0 && old.member.id & 0x1000_0000 != 0 {
            return Err(CompatibilityError::MissingInformation);
        }
        if !variable || invoke == InvokeKind::PropertyGet {
            taken.insert(old.member.id);
            let vtable_offset = (set == MemberSet::Interface).then_some(old.member.vtable_offset);
            kept.push(KeptMember { current: index, id: old.member.id, vtable_offset });
        }
    }

    let grown = match set {
        MemberSet::Events => current.len() != others,
        MemberSet::Interface => {
            let count = |source, getters_only: bool| {
                current
                    .iter()
                    .filter(|c| c.source == source && (!getters_only || c.member.invoke == InvokeKind::PropertyGet))
                    .count()
            };
            count(MemberSource::Procedure, false) != others || count(MemberSource::Variable, true) != variable_getters
        }
    };
    Ok(MemberMatching { kept, grown })
}

/// The parameters the source declares.
fn declared(member: &Member) -> Vec<&Element<NamedType>> {
    member.params.iter().map(|p| &p.1).filter(|e| e.flags & (PARAMFLAG_FLCID | PARAMFLAG_FRETVAL) == 0).collect()
}

/// The type the source declares as the result.
fn returned(member: &Member) -> &ProjectType {
    match member.params.iter().find(|p| p.1.flags & PARAMFLAG_FRETVAL != 0) {
        Some((_, Element { ty: TypeDesc::Pointer(value), .. })) => value,
        Some((_, element)) => &element.ty,
        None => &member.result.ty,
    }
}

fn difference(
    old: &Member,
    new: &Member,
    same_named: &dyn Fn(&NamedType, &NamedType) -> bool,
) -> Option<MemberDifference> {
    let (before, after) = (declared(old), declared(new));
    if before.len() != after.len() {
        return Some(MemberDifference::ParameterCount);
    }
    if (old.optional_params == -1) != (new.optional_params == -1) {
        return Some(MemberDifference::ParamArray);
    }
    if !same_type(returned(old), &published(returned(new)), same_named) {
        return Some(MemberDifference::ReturnType);
    }
    for (index, (a, b)) in before.into_iter().zip(after).enumerate() {
        let differs = |flag| (a.flags ^ b.flags) & flag != 0;
        let b_type = published(&b.ty);
        if matches!(a.ty, TypeDesc::Pointer(_)) != matches!(b_type, TypeDesc::Pointer(_)) {
            return Some(MemberDifference::Passing(index));
        }
        if differs(PARAMFLAG_FOPT) {
            return Some(MemberDifference::Optional(index));
        }
        let optional = a.flags & PARAMFLAG_FOPT != 0;
        if optional && differs(PARAMFLAG_FHASDEFAULT) {
            return Some(MemberDifference::HasDefault(index));
        }
        if !same_type(&a.ty, &b_type, same_named) {
            return Some(MemberDifference::ParameterType(index));
        }
        if optional && a.flags & PARAMFLAG_FHASDEFAULT != 0 {
            let same = match (&a.default, &b.default) {
                (Some(x), Some(y)) => same_value(x, y),
                (x, y) => x.is_none() && y.is_none(),
            };
            if !same {
                return Some(MemberDifference::DefaultValue(index));
            }
        }
    }
    None
}

/// A type of the project as its library publishes it: an object of the development environment
/// is `Object`, whether or not a pointer to it is declared.
fn published(ty: &ProjectType) -> ProjectType {
    let host = TypeDesc::Named(NamedType::HostObject);
    match ty {
        TypeDesc::Simple(VT_INT) => TypeDesc::Simple(VT_I4),
        TypeDesc::Pointer(inner) if **inner == host => TypeDesc::Simple(VT_DISPATCH),
        TypeDesc::Pointer(inner) => TypeDesc::Pointer(Box::new(published(inner))),
        TypeDesc::SafeArray(inner) => TypeDesc::SafeArray(Box::new(published(inner))),
        TypeDesc::FixedArray(inner, bounds) => TypeDesc::FixedArray(Box::new(published(inner)), bounds.clone()),
        other if *other == host => TypeDesc::Simple(VT_DISPATCH),
        other => other.clone(),
    }
}

fn is_enum(name: &NamedType) -> bool {
    match name {
        NamedType::Enum(_) => true,
        NamedType::Imported(imported) => imported.kind == ImportedKind::Enum,
        _ => false,
    }
}

pub(super) fn same_type(a: &ProjectType, b: &ProjectType, same_named: &dyn Fn(&NamedType, &NamedType) -> bool) -> bool {
    match (a, b) {
        (TypeDesc::Simple(x), TypeDesc::Simple(y)) => x == y,
        (TypeDesc::Pointer(x), TypeDesc::Pointer(y)) | (TypeDesc::SafeArray(x), TypeDesc::SafeArray(y)) => {
            same_type(x, y, same_named)
        }
        (TypeDesc::FixedArray(x, m), TypeDesc::FixedArray(y, n)) => m == n && same_type(x, y, same_named),
        (TypeDesc::Named(x), TypeDesc::Named(y)) => same_named(x, y),
        // An enumeration and a `Long` stand for each other.
        (TypeDesc::Named(name), TypeDesc::Simple(VT_I4)) | (TypeDesc::Simple(VT_I4), TypeDesc::Named(name)) => {
            is_enum(name)
        }
        _ => false,
    }
}

/// Defaults are the same when they have one type and the bytes that type occupies agree.
fn same_value(a: &Value, b: &Value) -> bool {
    match (a, b) {
        (Value::Integer(t, x), Value::Integer(u, y)) => {
            let bytes = match t {
                16 | 17 => 1,
                2 | 11 | 18 => 2,
                3 | 4 | 9 | 10 | 13 | 19 | 22 | 23 => 4,
                5..=7 => 8,
                _ => 0,
            };
            t == u && x.to_le_bytes()[..bytes] == y.to_le_bytes()[..bytes]
        }
        (Value::Single(x), Value::Single(y)) => x.to_bits() == y.to_bits(),
        (Value::Double(x), Value::Double(y)) | (Value::Date(x), Value::Date(y)) => {
            x.to_bits() == y.to_bits()
        }
        (Value::Empty, Value::Empty) | (Value::Null, Value::Null) => true,
        (Value::String(x), Value::String(y)) => x == y,
        (Value::Decimal(x), Value::Decimal(y)) => x == y,
        (Value::FileTime(x), Value::FileTime(y)) => x == y,
        _ => false,
    }
}
