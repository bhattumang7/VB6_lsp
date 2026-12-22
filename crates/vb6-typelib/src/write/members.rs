//! The functions of the interfaces a class publishes.

use super::build::Builder;
use super::*;

const PARAMFLAG_FIN: u16 = 0x1;
const PARAMFLAG_FLCID: u16 = 0x4;
const PARAMFLAG_FRETVAL: u16 = 0x8;
const FUNCFLAG_FRESTRICTED: u16 = 0x1;
const VT_VARIANT: u16 = 12;
const VT_DISPATCH: u16 = 9;
const VT_VOID: u16 = 24;
const VT_HRESULT: u16 = 25;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum VariableList {
    Ordinary,
    WithEvents,
}

pub(super) fn is_variant(ty: &ProjectType) -> bool {
    match ty {
        TypeDesc::Simple(VT_VARIANT) => true,
        TypeDesc::Named(NamedType::Imported(t)) => t.kind == ImportedKind::Alias { of_variant: true },
        _ => false,
    }
}

pub(super) fn is_object_type(name: &NamedType) -> bool {
    match name {
        NamedType::Class(_) | NamedType::HostObject => true,
        NamedType::Imported(t) => {
            matches!(t.kind, ImportedKind::Class | ImportedKind::Interface | ImportedKind::DispatchInterface)
        }
        NamedType::ObjectAlias(_) | NamedType::Enum(_) | NamedType::Record(_) => false,
    }
}

/// Whether a variable of this type can be `Set`.
pub(super) fn holds_objects(ty: &ProjectType) -> bool {
    match ty {
        TypeDesc::Simple(vt) => *vt == VT_DISPATCH || *vt == VT_VARIANT,
        TypeDesc::Named(name) => matches!(name, NamedType::ObjectAlias(_)) || is_variant(ty) || is_object_type(name),
        TypeDesc::Pointer(_) => true,
        TypeDesc::SafeArray(element) => match &**element {
            TypeDesc::Simple(vt) => *vt == VT_DISPATCH || *vt == VT_VARIANT,
            TypeDesc::Pointer(_) | TypeDesc::SafeArray(_) | TypeDesc::Named(_) => true,
            TypeDesc::FixedArray(..) => false,
        },
        TypeDesc::FixedArray(..) => false,
    }
}

fn names_of(member: &Member) -> Vec<String> {
    let assigns = matches!(member.invoke, InvokeKind::PropertyLet | InvokeKind::PropertySet);
    let named = member.params.len().saturating_sub(usize::from(assigns));
    std::iter::once(member.name.clone()).chain(member.params[..named].iter().map(|p| p.0.clone())).collect()
}

/// The names of a procedure as declared: its own and every parameter's. The result of a
/// procedure has an empty name, which is no name.
fn declared_names(member: &Member) -> Vec<String> {
    let mut names: Vec<String> =
        std::iter::once(member.name.clone()).chain(member.params.iter().map(|p| p.0.clone())).collect();
    if member.params.last().is_some_and(|p| p.1.flags & PARAMFLAG_FRETVAL != 0) {
        if let Some(result) = names.last_mut() {
            result.clear();
        }
    }
    names
}

/// The names a public procedure is published with. They are those of the first procedure
/// with its id, so the accessors of a property all take the names of the one declared first,
/// each as many as it has places for.
fn published_names(class: &Class, procedure: &Procedure) -> Vec<String> {
    let member = &procedure.member;
    let shares_id = |p: &&Procedure| p.member.id == member.id;
    let assigns = matches!(member.invoke, InvokeKind::PropertyLet | InvokeKind::PropertySet);
    let places = 1 + member.params.len() - usize::from(assigns);
    let taken = |from: &Procedure| {
        let mut names = declared_names(&from.member);
        names.truncate(places);
        names
    };
    if class.variables.iter().chain(&class.with_events_variables).any(|v| v.getter.id == member.id) {
        unimplemented!("name the parameters of `{}`, which has the id of a public variable", member.name);
    }
    let first_public = class.procedures.iter().filter(|p| p.public).find(shares_id).unwrap_or(procedure);
    let names = taken(first_public);
    let first = class.procedures.iter().find(shares_id).unwrap_or(procedure);
    if !first.public && taken(first) != names {
        unimplemented!(
            "name the parameters of `{}`, whose first accessor is not public and names them differently",
            member.name
        );
    }
    names
}

/// A member as a dispatch interface of events declares it.
pub(super) fn as_event(member: &Member) -> Member {
    let mut event = member.clone();
    event.kind = FunctionKind::Dispatch;
    event.result.flags &= !PARAMFLAG_FRETVAL;
    let mut index = 0;
    while index < event.params.len() {
        let flags = event.params[index].1.flags;
        if flags & PARAMFLAG_FLCID != 0 {
            event.params.remove(index);
        } else if flags & PARAMFLAG_FRETVAL != 0 {
            let (_, mut returned) = event.params.remove(index);
            if let TypeDesc::Pointer(inner) = returned.ty {
                returned.ty = *inner;
            }
            returned.flags |= event.result.flags & 0x20;
            event.result = returned;
            return event;
        } else {
            index += 1;
        }
    }
    if event.result.ty == TypeDesc::Simple(VT_HRESULT) {
        event.result.ty = TypeDesc::Simple(VT_VOID);
    }
    event
}

/// The accessors the interface has for a public variable: the one that reads it, then those
/// that assign and `Set` it. `None` when `getter` does not return a value through a pointer.
pub(super) fn variable_accessors(getter: &Member, list: VariableList) -> Option<Vec<Member>> {
    let mut member = getter.clone();
    member.kind = FunctionKind::PureVirtual;
    let last = member.params.len().checked_sub(1)?;
    let mut out = vec![member.clone()];

    let TypeDesc::Pointer(value) = member.params[last].1.ty.clone() else {
        return None;
    };
    let value = *value;
    let (core, by_pointer) = match &value {
        TypeDesc::Pointer(inner) => (&**inner, true),
        other => (other, false),
    };
    let variant = is_variant(core);
    let no_let = match core {
        TypeDesc::Simple(vt) => *vt == VT_DISPATCH,
        TypeDesc::Named(named) => match list {
            VariableList::Ordinary => is_object_type(named),
            VariableList::WithEvents => true,
        },
        _ => false,
    };
    let passed = if variant && !by_pointer { TypeDesc::Pointer(Box::new(value.clone())) } else { value.clone() };
    member.params[last].1 = Element { ty: passed, flags: PARAMFLAG_FIN, default: member.params[last].1.default.clone() };

    // Assigning and `Set` have the second and third slot, also when nothing assigns.
    let mut accessor = |invoke, offset| {
        member.invoke = invoke;
        member.vtable_offset = getter.vtable_offset + offset;
        out.push(member.clone());
    };
    if !no_let {
        accessor(InvokeKind::PropertyLet, 4);
    }
    if holds_objects(&value) {
        accessor(InvokeKind::PropertySet, 8);
    }
    Some(out)
}

impl Builder<'_> {
    fn add_function(&mut self, ty: usize, index: usize, member: &Member, names: Vec<String>) -> Result<(), BuildError> {
        let function = Function {
            id: member.id,
            kind: member.kind,
            invoke: member.invoke,
            calling_convention: member.calling_convention,
            params: member.params.iter().map(|p| self.element(&p.1)).collect::<Result<_, _>>()?,
            optional_params: member.optional_params,
            vtable_offset: member.vtable_offset,
            result: self.element(&member.result)?,
            flags: member.flags,
        };
        self.on(ty, TypeCall::AddFunction { index, function });
        self.on(ty, TypeCall::SetFunctionNames { index, names });
        if let Some(text) = &member.doc_string {
            self.on(ty, TypeCall::SetFunctionDocString { index, text: text.clone() });
        }
        if member.help_context != 0 {
            self.on(ty, TypeCall::SetFunctionHelpContext { index, context: member.help_context });
        }
        Ok(())
    }

    /// The accessors of a public variable, starting at `next`.
    fn variable(&mut self, ty: usize, next: &mut usize, variable: &PublicVariable, list: VariableList) -> Result<(), BuildError> {
        let accessors = variable_accessors(&variable.getter, list)
            .ok_or_else(|| BuildError::BadGetter(variable.getter.name.clone()))?;
        for (number, member) in accessors.iter().enumerate() {
            let names = if number == 0 { vec![member.name.clone(); 2] } else { names_of(member) };
            self.add_function(ty, *next, member, names)?;
            *next += 1;
        }
        Ok(())
    }

    /// The members of `base` and of what it derives from, inserted ahead of those already there.
    fn base_members(&mut self, ty: usize, base: &BaseInterface) -> Result<(), BuildError> {
        let mut next = 0;
        for member in &base.members {
            if (member.kind != FunctionKind::Dispatch || base.dual) && member.flags & FUNCFLAG_FRESTRICTED == 0 {
                self.add_function(ty, next, member, names_of(member))?;
                next += 1;
            }
        }
        if !base.is_dispatch_root {
            for inner in &base.bases {
                self.base_members(ty, inner)?;
            }
        }
        Ok(())
    }

    /// Fill a class's default interface.
    pub(super) fn interface_members(&mut self, ty: usize, class: &Class) -> Result<(), BuildError> {
        let mut next = 0;
        for variable in &class.variables {
            self.variable(ty, &mut next, variable, VariableList::Ordinary)?;
        }
        for variable in &class.with_events_variables {
            self.variable(ty, &mut next, variable, VariableList::WithEvents)?;
        }
        for procedure in class.procedures.iter().filter(|p| p.public) {
            let mut member = procedure.member.clone();
            member.kind = FunctionKind::PureVirtual;
            self.add_function(ty, next, &member, published_names(class, procedure))?;
            next += 1;
        }
        if class.repeat_base_members {
            for base in &class.bases {
                self.base_members(ty, base)?;
            }
        }
        Ok(())
    }

    /// Fill a class's events interface.
    pub(super) fn event_members(&mut self, ty: usize, events: &[Member]) -> Result<(), BuildError> {
        for (index, event) in events.iter().enumerate() {
            let event = as_event(event);
            self.add_function(ty, index, &event, names_of(&event))?;
        }
        Ok(())
    }
}
