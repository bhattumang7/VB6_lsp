//! Binary compatibility: how the types of an earlier version of a project's library are matched
//! with the project that is being built.
//!
//! This is the matching of types. It decides which earlier type each object module, event set,
//! enum and record continues, and with which identifiers. The members of a matched type are
//! compared separately, when the module is laid out.
//!
//! A command-line build cannot accept an incompatibility: the first one ends it.

use super::build::{coclass_flags, is_public};
use super::project::*;

const TYPEFLAG_APPOBJECT: u16 = 0x1;
const TYPEFLAG_CANCREATE: u16 = 0x2;
const TYPEFLAG_HIDDEN: u16 = 0x10;
const IMPLTYPEFLAG_DEFAULT: u16 = 0x1;

/// The version-compatible component's type library.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct EarlierLibrary {
    pub name: String,
    /// Its types in library order.
    pub types: Vec<EarlierType>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct EarlierType {
    pub name: String,
    /// `TYPEFLAG_*` bits.
    pub flags: u16,
    pub id: Guid,
    pub kind: EarlierKind,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum EarlierKind {
    Enum,
    Record,
    Module,
    Interface,
    DispatchInterface {
        /// The source interface ids the component's file records for this event interface.
        source_ids: Option<Vec<Guid>>,
    },
    CoClass {
        implemented: Vec<EarlierImplemented>,
    },
    Alias,
    Union,
}

/// An interface a coclass lists.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct EarlierImplemented {
    /// `IMPLTYPEFLAG_*` bits.
    pub flags: u16,
    /// `None` when the library it comes from cannot be loaded or no longer describes it.
    pub interface: Option<InterfaceIdentity>,
}

/// What identifies an interface: it is the same one if either part agrees.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct InterfaceIdentity {
    pub id: Guid,
    pub name: String,
}

/// What the project says about itself beyond its [`Project`] description.
pub struct CompatibilityInput<'a> {
    pub project: &'a Project,
    /// Names of the public enums declared outside object modules.
    pub module_enums: &'a [String],
    /// Names of the public user-defined types declared outside object modules.
    pub module_records: &'a [String],
    /// The name of an interface of another library that a class implements.
    pub imported_interface_name: &'a dyn Fn(&ImportedType) -> String,
}

/// A way the project no longer serves programs built against the earlier component.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Incompatibility {
    /// The project's name differs from the earlier library's.
    ProjectName {
        earlier: String,
        current: String,
    },
    /// A class is missing.
    MissingClass {
        name: String,
    },
    /// An interface that no class of the project continues.
    MissingInterface {
        name: String,
    },
    /// The events interface of a class is missing.
    MissingEventInterface {
        class: String,
    },
    MissingEnum {
        name: String,
    },
    MissingRecord {
        name: String,
    },
    /// A class no longer implements an interface.
    MissingImplements {
        class: String,
        interface: String,
    },
    /// The class was `GlobalSingleUse` or `GlobalMultiUse` and is not now.
    NoLongerGlobal {
        class: String,
    },
    /// The class could be created and now cannot.
    NoLongerCreatable {
        class: String,
    },
    /// The class could not be created and now can.
    NowCreatable {
        class: String,
    },
}

/// Why matching stopped.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum CompatibilityError {
    Incompatible(Incompatibility),
    /// The component's file does not hold what a compatible component must.
    MissingInformation,
    /// An implemented interface of the earlier component cannot be found.
    BadImplementsReference,
}

/// What an object module continues. Indexes are into [`EarlierLibrary::types`].
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct ClassMatch {
    /// The earlier default interface: its index is the class's position.
    pub interface: Option<(u32, Guid)>,
    /// The earlier coclass.
    pub coclass: Option<(u32, Guid)>,
    /// The earlier events interface, with the source interface ids recorded for it.
    pub events: Option<(u32, Vec<Guid>)>,
}

/// An enum or record that continues an earlier one.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct UserTypeMatch {
    pub name: String,
    pub earlier: u32,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Matching {
    /// One entry for each of the project's classes, in order.
    pub classes: Vec<ClassMatch>,
    pub user_types: Vec<UserTypeMatch>,
    /// The library holds another number of types than the earlier one, which calls for a new
    /// minor version.
    pub new_minor_version: bool,
}

/// Names are equal ignoring case.
fn same_name(a: &str, b: &str) -> bool {
    if a.to_lowercase() == b.to_lowercase() {
        return true;
    }
    if a.is_ascii() && b.is_ascii() {
        return false;
    }
    unimplemented!("compare non-ASCII names ignoring case, kana type and width in the project's locale: {a} and {b}")
}

/// How the name of an earlier type is read.
struct Reading<'a> {
    name: &'a str,
    underscored: bool,
    /// The events interface of a class, `__Name`.
    event: bool,
    /// A type that stands for the class itself.
    class_like: bool,
}

fn read_name(earlier: &EarlierType, control_project: bool) -> Reading<'_> {
    let underscored = earlier.name.starts_with('_');
    let dispatch = matches!(earlier.kind, EarlierKind::DispatchInterface { .. });
    let plain = |class_like| Reading { name: &earlier.name, underscored, event: false, class_like };
    if !dispatch || !(underscored || control_project) {
        return plain(matches!(earlier.kind, EarlierKind::CoClass { .. }));
    }
    if let Some(name) = earlier.name.strip_prefix("__") {
        return Reading { name, underscored, event: true, class_like: false };
    }
    if earlier.flags & TYPEFLAG_HIDDEN != 0 {
        let mut rest = earlier.name.chars();
        rest.next();
        return Reading { name: rest.as_str(), underscored, event: false, class_like: true };
    }
    plain(!underscored)
}

/// The interface of the module's `Implements` list that `wanted` names, if any.
fn implements(input: &CompatibilityInput, matches: &[ClassMatch], class: &Class, wanted: &InterfaceIdentity) -> bool {
    let bare = |name: &str| name.trim_start_matches('_').to_string();
    class.implements.iter().any(|named| {
        let (id, name) = match named {
            NamedType::Class(other) => {
                let (index, found) = input
                    .project
                    .classes
                    .iter()
                    .enumerate()
                    .find(|(_, c)| same_name(&c.name, other))
                    .expect("Implements names a class of the project");
                let id = matches[index].interface.map_or(found.interface_id, |(_, id)| id);
                (id, found.name.clone())
            }
            NamedType::Imported(imported) | NamedType::ObjectAlias(imported) => {
                (imported.type_guid, (input.imported_interface_name)(imported))
            }
            other => unimplemented!("identify the interface Implements names: {other:?}"),
        };
        id == wanted.id || same_name(&bare(&name), &bare(&wanted.name))
    })
}

/// The enum or record of the project that an earlier one continues.
fn has_user_type(input: &CompatibilityInput, name: &str, record: bool) -> bool {
    let outside = if record { input.module_records } else { input.module_enums };
    outside.iter().any(|other| same_name(other, name))
        || input
            .project
            .classes
            .iter()
            .filter(|class| is_public(&class.kind))
            .flat_map(|class| &class.types)
            .any(|t| matches!(t.body, UserTypeBody::Record(_)) == record && same_name(&t.name, name))
}

/// Matches the types of `earlier` with the project.
pub fn match_earlier_types(
    input: &CompatibilityInput,
    earlier: &EarlierLibrary,
) -> Result<Matching, CompatibilityError> {
    let project = input.project;
    let incompatible = |what| Err(CompatibilityError::Incompatible(what));
    if !same_name(&project.name, &earlier.name) {
        return incompatible(Incompatibility::ProjectName {
            earlier: earlier.name.clone(),
            current: project.name.clone(),
        });
    }
    let mut classes = vec![ClassMatch::default(); project.classes.len()];
    let mut user_types = Vec::new();
    let mut hidden_aliases = 0;

    for (index, old) in (0u32..).zip(&earlier.types) {
        if old.kind == EarlierKind::Alias && old.flags & TYPEFLAG_HIDDEN != 0 {
            hidden_aliases += 1;
            continue;
        }
        let reading = read_name(old, project.control_project);
        let module = project.classes.iter().position(|c| same_name(&c.name, reading.name));
        let public = module.filter(|&m| is_public(&project.classes[m].kind));
        let global = public.is_some_and(|m| coclass_flags(&project.classes[m].kind) & TYPEFLAG_APPOBJECT != 0);
        let coclass = matches!(old.kind, EarlierKind::CoClass { .. });
        let could_create = old.flags & TYPEFLAG_CANCREATE != 0;

        let mut matched = false;
        if let Some(m) = public {
            let class = &project.classes[m];
            let creatable = coclass_flags(&class.kind) & TYPEFLAG_CANCREATE != 0;
            let lost_creation = could_create && !project.control_project && !creatable;
            let direct = !lost_creation && ((coclass && !reading.event) || reading.class_like);
            match &old.kind {
                EarlierKind::DispatchInterface { source_ids } if reading.event => {
                    let ids = source_ids.clone().ok_or(CompatibilityError::MissingInformation)?;
                    classes[m].events = Some((index, ids));
                    matched = true;
                }
                EarlierKind::DispatchInterface { .. }
                    if direct || (!reading.class_like && !creatable && !reading.underscored) =>
                {
                    classes[m].interface = Some((index, old.id));
                    matched = true;
                }
                EarlierKind::CoClass { implemented } if direct => {
                    for entry in implemented.iter().filter(|e| e.flags & IMPLTYPEFLAG_DEFAULT == 0) {
                        let wanted = entry.interface.as_ref().ok_or(CompatibilityError::BadImplementsReference)?;
                        if !implements(input, &classes, class, wanted) {
                            return incompatible(Incompatibility::MissingImplements {
                                class: reading.name.to_string(),
                                interface: wanted.name.trim_start_matches('_').to_string(),
                            });
                        }
                    }
                    classes[m].coclass = Some((index, old.id));
                    matched = true;
                }
                _ => {}
            }
        }

        let record = old.kind == EarlierKind::Record;
        if !matched && (record || old.kind == EarlierKind::Enum) && has_user_type(input, reading.name, record) {
            user_types.push(UserTypeMatch { name: reading.name.to_string(), earlier: index });
            matched = true;
        }

        let reported = !matched
            && (!reading.class_like
                || coclass
                || (project.control_project
                    && matches!(old.kind, EarlierKind::DispatchInterface { .. })
                    && !reading.underscored));
        let lost_global = old.flags & TYPEFLAG_APPOBJECT != 0 && !global;
        if !reported && !lost_global {
            continue;
        }

        let name = reading.name.to_string();
        let creatable =
            module.filter(|_| coclass).map(|m| coclass_flags(&project.classes[m].kind) & TYPEFLAG_CANCREATE != 0);
        return incompatible(if lost_global {
            Incompatibility::NoLongerGlobal { class: name }
        } else if creatable == Some(false) && could_create {
            Incompatibility::NoLongerCreatable { class: name }
        } else if creatable == Some(true) && !could_create {
            Incompatibility::NowCreatable { class: name }
        } else if record {
            Incompatibility::MissingRecord { name }
        } else if old.kind == EarlierKind::Enum {
            Incompatibility::MissingEnum { name }
        } else if reading.class_like {
            Incompatibility::MissingClass { name }
        } else if reading.event {
            Incompatibility::MissingEventInterface { class: name }
        } else {
            Incompatibility::MissingInterface { name }
        });
    }

    let expected: usize = project
        .classes
        .iter()
        .filter(|class| is_public(&class.kind))
        .map(|class| 2 + usize::from(class.events.is_some()) + class.types.len())
        .sum();
    Ok(Matching { classes, user_types, new_minor_version: earlier.types.len() - hidden_aliases != expected })
}
