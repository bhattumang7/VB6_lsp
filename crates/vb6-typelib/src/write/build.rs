//! The order in which a library's types are created and filled.

use super::names::PROJECT_LCID;
use super::*;

/// Attaches the version of the tool that wrote a library, and a class's interface mark.
const TOOL_DATA: Guid = Guid::from_u128(0x50867b00_bb69_11d0_a8ff_00a0c9110059);
const TOOL_VERSION: i32 = 9782;

const LIBFLAG_FCONTROL: u16 = 0x2;
const TYPEFLAG_FAPPOBJECT: u16 = 0x1;
const TYPEFLAG_FCANCREATE: u16 = 0x2;
const TYPEFLAG_FLICENSED: u16 = 0x4;
const TYPEFLAG_FHIDDEN: u16 = 0x10;
const TYPEFLAG_FCONTROL: u16 = 0x20;
const VT_I4: u16 = 3;
const VT_DISPATCH: u16 = 9;
const VT_INT: u16 = 22;
/// Hidden, dual, non-extensible, automation compatible.
const INTERFACE_FLAGS: u16 = 0x1d0;
/// Hidden, non-extensible.
const EVENTS_FLAGS: u16 = 0x90;
const IMPLTYPEFLAG_DEFAULT: u16 = 0x1;
const IMPLTYPEFLAG_DEFAULT_SOURCE: u16 = 0x3;
const RECORD_ALIGNMENT: u16 = 4;

fn transaction_data(transaction: Transaction) -> Guid {
    let first: u128 = match transaction {
        Transaction::NotSupported => 0x17093cc6,
        Transaction::Required => 0x17093cc5,
        Transaction::Supported => 0x17093cc8,
        Transaction::RequiresNew => 0x17093cc7,
    };
    Guid::from_u128(first << 96 | 0x9bd2_11cf_aa4f_304b_f89c_0001)
}

/// Whether the module is published in the library.
pub(super) fn is_public(kind: &ModuleKind) -> bool {
    match *kind {
        ModuleKind::Class(settings) => settings.instancing != Instancing::Private,
        ModuleKind::UserControl { public, .. }
        | ModuleKind::PropertyPage { public }
        | ModuleKind::UserDocument { public }
        | ModuleKind::Designer { public, .. } => public,
    }
}

fn is_creatable(instancing: Instancing) -> bool {
    !matches!(instancing, Instancing::Private | Instancing::PublicNotCreatable)
}

/// The `TYPEFLAG_*` bits of the module's coclass. Controls, property pages and user documents
/// are never marked as creatable.
pub(super) fn coclass_flags(kind: &ModuleKind) -> u16 {
    let bit = |set: bool, flag: u16| if set { flag } else { 0 };
    match *kind {
        ModuleKind::Class(settings) => {
            let global = matches!(settings.instancing, Instancing::GlobalSingleUse | Instancing::GlobalMultiUse);
            bit(global, TYPEFLAG_FAPPOBJECT) | bit(is_creatable(settings.instancing), TYPEFLAG_FCANCREATE)
        }
        ModuleKind::UserControl { licensed, .. } => TYPEFLAG_FCONTROL | bit(licensed, TYPEFLAG_FLICENSED),
        ModuleKind::PropertyPage { .. } | ModuleKind::UserDocument { .. } => 0,
        ModuleKind::Designer { creatable, .. } => bit(creatable, TYPEFLAG_FCANCREATE),
    }
}

/// The value attached to a class's default interface that records its data and persistence
/// behaviour; 0 for none.
fn behaviour_mark(kind: &ModuleKind) -> i32 {
    let ModuleKind::Class(settings) = *kind else {
        return 0;
    };
    i32::from(settings.data_source)
        | i32::from(settings.data_binding != DataBinding::None) << 1
        | i32::from(settings.persistable && is_creatable(settings.instancing)) << 2
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum BuildError {
    /// Two types of the library would have this name.
    NameConflict(String),
    /// A signature names a type of the project that the library does not publish.
    UnknownType(String),
    /// A public variable's read accessor does not end in a pointer parameter.
    BadGetter(String),
    /// A `VT_*` type that a public signature cannot use.
    UnsupportedType(u16),
    /// A signature names a coclass of another library instead of its default interface.
    CoClassType(String),
    /// The named procedure has the id of a public variable: the names it takes are not
    /// implemented.
    VariableId(String),
    /// The first accessor of the named property is not public and names the parameters
    /// otherwise than the first public one: the names it takes are not implemented.
    HiddenAccessorNames(String),
}

pub(super) struct Builder<'p> {
    project: &'p Project,
    calls: Vec<LibraryCall>,
    names: Vec<(String, Kind)>,
}

impl Builder<'_> {
    fn call(&mut self, call: LibraryCall) {
        self.calls.push(call);
    }

    pub(super) fn on(&mut self, index: usize, call: TypeCall) {
        self.calls.push(LibraryCall::Type { index, call });
    }

    fn create(&mut self, name: String, kind: Kind) -> Result<usize, BuildError> {
        if self.names.iter().any(|(n, _)| n.to_lowercase() == name.to_lowercase()) {
            return Err(BuildError::NameConflict(name));
        }
        self.names.push((name.clone(), kind));
        self.call(LibraryCall::CreateType { name, kind });
        Ok(self.names.len() - 1)
    }

    fn find(&self, name: &str, kind: Kind) -> Option<usize> {
        self.names.iter().position(|(n, k)| *k == kind && n.eq_ignore_ascii_case(name))
    }

    fn reference(&self, named: &NamedType) -> Result<TypeRef, BuildError> {
        let (name, found) = match named {
            NamedType::Imported(t) if t.kind == ImportedKind::Class => {
                return Err(BuildError::CoClassType(t.file.clone()))
            }
            NamedType::Imported(t) | NamedType::ObjectAlias(t) => return Ok(TypeRef::Imported(t.clone())),
            NamedType::HostObject => unreachable!("published as `Object`, not referred to"),
            NamedType::Class(n) => (n, self.find(&format!("_{n}"), Kind::Interface)),
            NamedType::Enum(n) => (n, self.find(n, Kind::Enum)),
            NamedType::Record(n) => (n, self.find(n, Kind::Record)),
        };
        if let Some(index) = found {
            return Ok(TypeRef::Local(index));
        }
        let left_out = matches!(named, NamedType::Class(_))
            && self.project.classes.iter().any(|c| is_public(&c.kind) && c.name.eq_ignore_ascii_case(name));
        if left_out {
            unimplemented!("refer to the compiler's own description of a public class left out of the library");
        }
        Err(BuildError::UnknownType(name.clone()))
    }

    fn type_desc(&self, ty: &ProjectType) -> Result<LibraryType, BuildError> {
        Ok(match ty {
            TypeDesc::Simple(VT_INT) => TypeDesc::Simple(VT_I4),
            TypeDesc::Simple(vt @ (0..=14 | 17 | 24 | 25 | 30 | 31)) => TypeDesc::Simple(*vt),
            TypeDesc::Simple(vt) => return Err(BuildError::UnsupportedType(*vt)),
            TypeDesc::Named(NamedType::HostObject) => TypeDesc::Simple(VT_DISPATCH),
            // A pointer to an object of the environment is `Object` itself.
            TypeDesc::Pointer(inner) if **inner == TypeDesc::Named(NamedType::HostObject) => TypeDesc::Simple(VT_DISPATCH),
            TypeDesc::Pointer(inner) => TypeDesc::Pointer(Box::new(self.type_desc(inner)?)),
            TypeDesc::SafeArray(inner) => TypeDesc::SafeArray(Box::new(self.type_desc(inner)?)),
            TypeDesc::FixedArray(inner, bounds) => TypeDesc::FixedArray(Box::new(self.type_desc(inner)?), bounds.clone()),
            TypeDesc::Named(named) => TypeDesc::Named(self.reference(named)?),
        })
    }

    pub(super) fn element(&self, element: &Element<NamedType>) -> Result<Element<TypeRef>, BuildError> {
        Ok(Element { ty: self.type_desc(&element.ty)?, flags: element.flags, default: element.default.clone() })
    }

    fn library_attributes(&mut self) {
        let p = self.project;
        self.call(LibraryCall::SetCustomData(TOOL_DATA, TOOL_VERSION));
        self.call(LibraryCall::SetLocale(PROJECT_LCID));
        self.call(LibraryCall::SetName(p.name.clone()));
        if let Some(text) = &p.doc_string {
            self.call(LibraryCall::SetDocString(text.clone()));
        }
        self.call(LibraryCall::SetHelpContext(p.help_context));
        if let Some(file) = &p.help_file {
            self.call(LibraryCall::SetHelpFile(file.clone()));
        }
        self.call(LibraryCall::SetVersion(p.version.0, p.version.1));
        self.call(LibraryCall::SetGuid(p.library_id));
        let control = if p.control_project { LIBFLAG_FCONTROL } else { 0 };
        self.call(LibraryCall::SetLibraryFlags(p.library_flags | control));
    }

    /// The default interface, the class and the aliases that keep earlier interface GUIDs.
    /// Returns the position of the default interface.
    fn class_types(&mut self, class: &Class) -> Result<usize, BuildError> {
        let interface_name = format!("_{}", class.name);
        let interface = self.create(interface_name.clone(), Kind::Interface)?;
        let mark = behaviour_mark(&class.kind);
        if mark != 0 {
            self.on(interface, TypeCall::SetCustomData(TOOL_DATA, mark));
        }

        let coclass = self.create(class.name.clone(), Kind::CoClass)?;
        self.on(coclass, TypeCall::SetGuid(class.class_id));
        self.on(coclass, TypeCall::SetVersion(class.version.0, class.version.1));
        self.on(coclass, TypeCall::SetTypeFlags(coclass_flags(&class.kind)));
        if let ModuleKind::Class(ClassSettings { transaction: Some(transaction), .. }) = class.kind {
            self.on(coclass, TypeCall::SetCustomData(transaction_data(transaction), 0));
        }
        self.class_help(coclass, class);

        self.on(interface, TypeCall::SetTypeFlags(INTERFACE_FLAGS));
        self.on(interface, TypeCall::SetGuid(class.interface_id));
        self.class_help(interface, class);
        self.on(interface, TypeCall::SetVersion(class.version.0, class.version.1));
        self.on(interface, TypeCall::AddImplementedType { index: 0, ty: TypeRef::Dispatch });

        let old = class.compatibility.as_ref().map_or(&[][..], |c| &c.old_interface_ids);
        for (number, id) in old.iter().enumerate() {
            let alias = self.create(format!("{interface_name}___v{number}"), Kind::Alias)?;
            self.on(alias, TypeCall::SetGuid(*id));
            self.on(alias, TypeCall::SetVersion(class.version.0, number as u16));
            self.on(alias, TypeCall::SetTypeFlags(TYPEFLAG_FHIDDEN));
            self.on(alias, TypeCall::SetAlias(TypeDesc::Named(TypeRef::Local(interface))));
        }
        Ok(interface)
    }

    fn class_help(&mut self, ty: usize, class: &Class) {
        if let Some(text) = &class.doc_string {
            self.on(ty, TypeCall::SetDocString(text.clone()));
        }
        self.on(ty, TypeCall::SetHelpContext(class.help_context));
    }

    /// Classes of an earlier version keep their order; new ones follow in project order.
    /// Returns the position of each class's default interface. A compatible class whose earlier
    /// position is passed over gets none.
    fn classes(&mut self) -> Result<Vec<Option<usize>>, BuildError> {
        let project = self.project;
        let classes = &project.classes;
        let mut positions: Vec<Option<usize>> = vec![None; classes.len()];
        let kept = |c: &Class| c.compatibility.as_ref().filter(|_| is_public(&c.kind)).map(|k| u64::from(k.position));
        if let Some(highest) = classes.iter().filter_map(kept).max() {
            let mut slot = 0u64;
            while slot <= highest {
                let mut matched = false;
                for (i, class) in classes.iter().enumerate() {
                    if highest < slot {
                        break;
                    }
                    if kept(class) == Some(slot) && positions[i].is_none() {
                        positions[i] = Some(self.class_types(class)?);
                        matched = true;
                        slot += if project.single_position_per_class { 1 } else { 2 };
                    }
                }
                if !matched {
                    slot += 1;
                }
            }
        }
        for (i, class) in classes.iter().enumerate() {
            if is_public(&class.kind) && class.compatibility.is_none() {
                positions[i] = Some(self.class_types(class)?);
            }
        }
        Ok(positions)
    }

    fn events_type(&mut self, class: &Class, events: &EventSet) -> Result<usize, BuildError> {
        let ty = self.create(format!("__{}", class.name), Kind::DispatchInterface)?;
        self.on(ty, TypeCall::SetTypeFlags(EVENTS_FLAGS));
        self.on(ty, TypeCall::SetGuid(events.id));
        self.class_help(ty, class);
        self.on(ty, TypeCall::SetVersion(class.version.0, class.version.1));
        self.on(ty, TypeCall::AddImplementedType { index: 0, ty: TypeRef::Dispatch });
        Ok(ty)
    }

    /// An enum or record type, without its members.
    fn user_type(&mut self, class: &Class, user: &UserType, id: Guid) -> Result<usize, BuildError> {
        let kind = match user.body {
            UserTypeBody::Enum(_) => Kind::Enum,
            UserTypeBody::Record(_) => Kind::Record,
        };
        let ty = self.create(user.name.clone(), kind)?;
        self.on(ty, TypeCall::SetGuid(id));
        if let Some(text) = &class.doc_string {
            self.on(ty, TypeCall::SetDocString(text.clone()));
        }
        if class.help_context != 0 {
            self.on(ty, TypeCall::SetHelpContext(class.help_context));
        }
        self.on(ty, TypeCall::SetVersion(1, 0));
        if kind == Kind::Record {
            self.on(ty, TypeCall::SetAlignment(RECORD_ALIGNMENT));
        }
        Ok(ty)
    }

    fn user_members(&mut self, ty: usize, user: &UserType) -> Result<(), BuildError> {
        match &user.body {
            UserTypeBody::Enum(members) => {
                for (index, (name, value)) in members.iter().enumerate() {
                    let value = Value::Integer(3, i64::from(*value));
                    self.on(ty, TypeCall::AddVariable { index, variable: Variable::Constant { value } });
                    self.on(ty, TypeCall::SetVariableName { index, name: name.clone() });
                    self.on(ty, TypeCall::SetVariableDocString { index, text: name.clone() });
                }
                self.on(ty, TypeCall::LayOut);
            }
            UserTypeBody::Record(fields) => {
                for (index, (name, field)) in fields.iter().enumerate() {
                    let field = self.type_desc(field)?;
                    self.on(ty, TypeCall::AddVariable { index, variable: Variable::Field { ty: field } });
                    self.on(ty, TypeCall::SetVariableName { index, name: name.clone() });
                    self.on(ty, TypeCall::SetVariableDocString { index, text: name.clone() });
                }
            }
        }
        Ok(())
    }

    /// The default interface's functions, then what the class implements and raises.
    fn fill_class(&mut self, class: &Class, interface: usize, events: Option<usize>) -> Result<(), BuildError> {
        self.interface_members(interface, class)?;
        self.on(interface, TypeCall::LayOut);

        let coclass = interface + 1;
        self.on(coclass, TypeCall::AddImplementedType { index: 0, ty: TypeRef::Local(interface) });
        self.on(coclass, TypeCall::SetImplementedTypeFlags { index: 0, flags: IMPLTYPEFLAG_DEFAULT });
        let mut index = 0;
        for implemented in &class.implements {
            index += 1;
            let ty = self.reference(implemented)?;
            self.on(coclass, TypeCall::AddImplementedType { index, ty });
            self.on(coclass, TypeCall::SetImplementedTypeFlags { index, flags: 0 });
        }
        if let (Some(ty), Some(set)) = (events, &class.events) {
            self.event_members(ty, &set.events)?;
            self.on(ty, TypeCall::LayOut);
            index += 1;
            self.on(coclass, TypeCall::AddImplementedType { index, ty: TypeRef::Local(ty) });
            self.on(coclass, TypeCall::SetImplementedTypeFlags { index, flags: IMPLTYPEFLAG_DEFAULT_SOURCE });
        }
        self.on(coclass, TypeCall::LayOut);
        Ok(())
    }
}

/// The operations that create the library of `project`, or `None` when it publishes no class
/// and so has no library. `new_guid` supplies a GUID for each enum or type that has none, asked
/// in project and declaration order.
pub fn build_library(project: &Project, new_guid: &mut dyn FnMut() -> Guid) -> Result<Option<Vec<LibraryCall>>, BuildError> {
    let type_ids: Vec<Vec<Guid>> =
        project.classes.iter().map(|c| c.types.iter().map(|t| t.id.unwrap_or_else(&mut *new_guid)).collect()).collect();
    if !project.classes.iter().any(|c| is_public(&c.kind)) {
        return Ok(None);
    }
    let mut b = Builder { project, calls: Vec::new(), names: Vec::new() };
    b.library_attributes();
    let positions = b.classes()?;
    let published: Vec<(usize, &Class, Option<usize>)> = project
        .classes
        .iter()
        .enumerate()
        .filter(|(_, class)| is_public(&class.kind))
        .map(|(i, class)| (i, class, positions[i]))
        .collect();

    let mut events = Vec::new();
    for &(_, class, _) in &published {
        events.push(match &class.events {
            Some(set) if !set.events.is_empty() => Some(b.events_type(class, set)?),
            _ => None,
        });
    }

    // For each class its enums come before its records.
    let mut user_types = Vec::new();
    for &(i, class, _) in &published {
        let mut own = Vec::new();
        for enums in [true, false] {
            for (j, user) in class.types.iter().enumerate() {
                if matches!(user.body, UserTypeBody::Enum(_)) == enums {
                    own.push((b.user_type(class, user, type_ids[i][j])?, user));
                }
            }
        }
        user_types.push(own);
    }

    for ((&(_, class, interface), events), own) in published.iter().zip(events).zip(user_types) {
        // A class that was left out keeps its events and user types, without their members.
        let Some(interface) = interface else {
            continue;
        };
        b.fill_class(class, interface, events)?;
        for (ty, user) in own {
            b.user_members(ty, user)?;
        }
    }
    b.call(LibraryCall::Save);
    Ok(Some(b.calls))
}
