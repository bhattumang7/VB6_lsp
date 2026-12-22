//! Binary compatibility: how the types of an earlier version of a project's library are matched
//! with the project that is being built.
//!
//! This is the matching of types. It decides which earlier type each object module, event set,
//! enum and record continues, and with which identifiers. The members of a matched type are
//! compared separately, with [`match_members`](super::match_members).
//!
//! A command-line build cannot accept an incompatibility: the first one ends it.

use encoding_rs::Encoding;

use super::names::{same_identifier, same_text};
use super::build::{coclass_flags, is_public};
use super::member_compat::{same_type, EarlierMember, MemberDifference};
use super::project::*;

const TYPEFLAG_APPOBJECT: u16 = 0x1;
const TYPEFLAG_CANCREATE: u16 = 0x2;
const TYPEFLAG_HIDDEN: u16 = 0x10;
const IMPLTYPEFLAG_DEFAULT: u16 = 0x1;

/// The version-compatible component's type library.
#[derive(Debug, Clone, PartialEq)]
pub struct EarlierLibrary {
    pub name: String,
    /// The library lacks the mark of the tool that makes these components.
    pub unmarked: bool,
    /// Its types in library order.
    pub types: Vec<EarlierType>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct EarlierType {
    pub name: String,
    /// `TYPEFLAG_*` bits.
    pub flags: u16,
    pub id: Guid,
    pub kind: EarlierKind,
}

#[derive(Debug, Clone, PartialEq)]
pub enum EarlierKind {
    /// Names and values.
    Enum(Vec<(String, i32)>),
    /// Names and types. A type of the earlier library itself is named as that library names it.
    Record(Vec<(String, ProjectType)>),
    /// A record with a field of a type that cannot be found.
    BrokenRecord(MissingType),
    Module,
    Interface,
    DispatchInterface(EarlierDispatch),
    CoClass {
        implemented: Vec<EarlierImplemented>,
    },
    Alias,
    Union,
}

/// What the component records about a default or event interface.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct EarlierDispatch {
    /// The source interface ids the component's file records for this event interface.
    pub source_ids: Option<Vec<Guid>>,
    /// The interface ids the component's file records for this default interface, the oldest
    /// first. The last one stands for the interface's own id.
    pub interface_ids: Option<Vec<Guid>>,
    pub version: (u16, u16),
    /// The size of the interface's table of functions, in bytes.
    pub size: u16,
    pub members: Vec<EarlierMember>,
    /// A member names a type that cannot be found; it is not listed.
    pub broken_reference: bool,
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
    /// The public enums and user-defined types declared outside object modules. They continue
    /// earlier ones by name; what they hold is not compared.
    pub module_types: &'a [UserType],
    /// The name of an interface of another library that a class implements.
    pub imported_interface_name: &'a dyn Fn(&ImportedType) -> String,
    /// The code page of the machine, in which the project's names are hashed.
    pub code_page: &'static Encoding,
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
    /// An enumeration lost a constant, or one has another value.
    EnumChanged {
        name: String,
    },
    /// A user-defined type does not have the fields it had, in the same order and of the same
    /// types.
    RecordChanged {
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
    /// An interface or event set no longer has a member.
    MissingMember {
        owner: String,
        member: String,
        invoke: InvokeKind,
    },
    /// A member with a `VB_UserMemId`, earlier or now, has another identifier.
    MemberIdChanged {
        owner: String,
        member: String,
        invoke: InvokeKind,
    },
    /// A member is declared differently.
    MemberChanged {
        owner: String,
        member: String,
        invoke: InvokeKind,
        difference: MemberDifference,
    },
}

/// What is missing when a type of another library cannot be found.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MissingType {
    /// The library cannot be loaded.
    Library,
    /// The library no longer describes the type.
    Type,
}

/// Why matching stopped.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum CompatibilityError {
    Incompatible(Incompatibility),
    /// The component's file does not hold what a compatible component must.
    MissingInformation,
    /// An implemented interface of the earlier component cannot be found.
    BadImplementsReference,
    /// A type a member of the earlier component names cannot be found.
    UnresolvedReference,
    /// A type a field of an earlier record names cannot be found.
    UnresolvedFieldType(MissingType),
}

impl CompatibilityError {
    /// The error number a command-line make reports. An incompatibility is reported as such;
    /// the failure of the compilation that follows it is not reported a second time.
    pub fn number(&self) -> u32 {
        match self {
            CompatibilityError::Incompatible(_) => 0x800a_c457,
            CompatibilityError::MissingInformation => 0x800a_9da6,
            CompatibilityError::BadImplementsReference => 0x800a_9db5,
            CompatibilityError::UnresolvedReference => 0x800a_9db6,
            CompatibilityError::UnresolvedFieldType(MissingType::Library) => 0x800a_0030,
            CompatibilityError::UnresolvedFieldType(MissingType::Type) => 0x800a_9db3,
        }
    }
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
    /// The library holds another number of types than the earlier one, or an enumeration has
    /// more constants, which calls for a new minor version.
    pub new_minor_version: bool,
}

/// Whether a named type of the earlier version and one of the project are the same type. The
/// project's own types are the same when they have the same name, those of other libraries
/// when they have the same GUID.
pub fn same_named_type(earlier: &NamedType, current: &NamedType, code_page: &'static Encoding) -> bool {
    match (earlier, current) {
        (NamedType::Class(a), NamedType::Class(b))
        | (NamedType::Enum(a), NamedType::Enum(b))
        | (NamedType::Record(a), NamedType::Record(b)) => same_identifier(a, b, code_page),
        (NamedType::Imported(a), NamedType::Imported(b))
        | (NamedType::ObjectAlias(a), NamedType::ObjectAlias(b)) => a.type_guid == b.type_guid,
        (a, b) => a == b,
    }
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

fn read_name(earlier: &EarlierType, unmarked: bool) -> Reading<'_> {
    let underscored = earlier.name.starts_with('_');
    let dispatch = matches!(earlier.kind, EarlierKind::DispatchInterface(_));
    let plain = |class_like| Reading { name: &earlier.name, underscored, event: false, class_like };
    if !dispatch || !(underscored || unmarked) {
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
                    .find(|(_, c)| same_identifier(&c.name, other, input.code_page))
                    .expect("Implements names a class of the project");
                let id = matches[index].interface.map_or(found.interface_id, |(_, id)| id);
                (id, found.name.clone())
            }
            NamedType::Imported(imported) | NamedType::ObjectAlias(imported) => {
                (imported.type_guid, (input.imported_interface_name)(imported))
            }
            other => unimplemented!("identify the interface Implements names: {other:?}"),
        };
        id == wanted.id || same_text(&bare(&name), &bare(&wanted.name))
    })
}

/// The enum or record of the project that an earlier one continues.
fn user_type<'a>(input: &CompatibilityInput<'a>, name: &str, record: bool) -> Option<&'a UserType> {
    let published = input.project.classes.iter().filter(|class| is_public(&class.kind)).flat_map(|class| &class.types);
    input
        .module_types
        .iter()
        .chain(published)
        .find(|t| matches!(t.body, UserTypeBody::Record(_)) == record && same_identifier(&t.name, name, input.code_page))
}

/// Compares the contents of an enum or record with the earlier one's. `Ok(true)` when the
/// enumeration has gained constants.
fn compare_user_type(
    old: &EarlierKind,
    new: &UserType,
    code_page: &'static Encoding,
) -> Result<bool, CompatibilityError> {
    let name = || new.name.clone();
    let incompatible = |what| Err(CompatibilityError::Incompatible(what));
    match (old, &new.body) {
        (EarlierKind::BrokenRecord(missing), UserTypeBody::Record(_)) => {
            Err(CompatibilityError::UnresolvedFieldType(*missing))
        }
        (EarlierKind::Enum(before), UserTypeBody::Enum(after)) => {
            let kept = before.len() <= after.len()
                && before.iter().all(|(constant, value)| {
                    after.iter().find(|(other, _)| same_identifier(constant, other, code_page)).is_some_and(|(_, v)| v == value)
                });
            match kept {
                true => Ok(after.len() > before.len()),
                false => incompatible(Incompatibility::EnumChanged { name: name() }),
            }
        }
        (EarlierKind::Record(before), UserTypeBody::Record(after)) => {
            let kept = (before.is_empty() || before.len() == after.len())
                && before
                    .iter()
                    .zip(after)
                    .all(|((a, x), (b, y))| {
                        let same_named = |a: &NamedType, b: &NamedType| same_named_type(a, b, code_page);
                        same_identifier(a, b, code_page) && same_type(x, y, &same_named)
                    });
            match kept {
                true => Ok(false),
                false => incompatible(Incompatibility::RecordChanged { name: name() }),
            }
        }
        _ => unreachable!("an enum or record continues one of its own kind"),
    }
}

/// Matches the types of `earlier` with the project.
pub fn match_earlier_types(
    input: &CompatibilityInput,
    earlier: &EarlierLibrary,
) -> Result<Matching, CompatibilityError> {
    let raises: Vec<bool> = input.project.classes.iter().map(|class| class.events.is_some()).collect();
    let (mut matching, contents) = match_type_names(input, &raises, earlier)?;
    let published: Vec<&UserType> =
        input.project.classes.iter().filter(|class| is_public(&class.kind)).flat_map(|class| &class.types).collect();
    let mut gained_constants = false;
    for content in contents.iter().filter(|c| published.iter().any(|own| std::ptr::eq(*own, c.new))) {
        gained_constants |= content.compare()?;
    }
    matching.new_minor_version |= gained_constants;
    Ok(matching)
}

/// The contents of a matched enum or record that are still to be compared.
pub(super) struct Contents<'e, 'p> {
    old: &'e EarlierKind,
    pub(super) new: &'p UserType,
    code_page: &'static Encoding,
}

impl Contents<'_, '_> {
    /// `Ok(true)` when the enumeration has gained constants.
    pub(super) fn compare(&self) -> Result<bool, CompatibilityError> {
        compare_user_type(self.old, self.new, self.code_page)
    }
}

/// [`match_earlier_types`] without the comparison of what enums and records hold, which is
/// returned in library order to be made module by module. `raises` says, for each class,
/// whether it declares events.
pub(super) fn match_type_names<'e, 'p>(
    input: &CompatibilityInput<'p>,
    raises: &[bool],
    earlier: &'e EarlierLibrary,
) -> Result<(Matching, Vec<Contents<'e, 'p>>), CompatibilityError> {
    let project = input.project;
    let incompatible = |what| Err(CompatibilityError::Incompatible(what));
    if !same_text(&project.name, &earlier.name) {
        return incompatible(Incompatibility::ProjectName {
            earlier: earlier.name.clone(),
            current: project.name.clone(),
        });
    }
    let mut classes = vec![ClassMatch::default(); project.classes.len()];
    let mut user_types = Vec::new();
    let mut hidden_aliases = 0;
    let mut contents = Vec::new();

    for (index, old) in (0u32..).zip(&earlier.types) {
        if old.kind == EarlierKind::Alias && old.flags & TYPEFLAG_HIDDEN != 0 {
            hidden_aliases += 1;
            continue;
        }
        let reading = read_name(old, earlier.unmarked);
        let module = project.classes.iter().position(|c| same_identifier(&c.name, reading.name, input.code_page));
        let public = module.filter(|&m| is_public(&project.classes[m].kind));
        let global = public.is_some_and(|m| coclass_flags(&project.classes[m].kind) & TYPEFLAG_APPOBJECT != 0);
        let coclass = matches!(old.kind, EarlierKind::CoClass { .. });
        let could_create = old.flags & TYPEFLAG_CANCREATE != 0;

        let mut matched = false;
        if let Some(m) = public {
            let class = &project.classes[m];
            let creatable = coclass_flags(&class.kind) & TYPEFLAG_CANCREATE != 0;
            let lost_creation = could_create && !earlier.unmarked && !creatable;
            let direct = !lost_creation && ((coclass && !reading.event) || reading.class_like);
            match &old.kind {
                EarlierKind::DispatchInterface(found) if reading.event => {
                    let ids = found.source_ids.clone().ok_or(CompatibilityError::MissingInformation)?;
                    classes[m].events = Some((index, ids));
                    matched = true;
                }
                EarlierKind::DispatchInterface(_)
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

        let record = matches!(old.kind, EarlierKind::Record(_) | EarlierKind::BrokenRecord(_));
        let enumeration = matches!(old.kind, EarlierKind::Enum(_));
        if !matched && (record || enumeration) {
            if let Some(found) = user_type(input, reading.name, record) {
                user_types.push(UserTypeMatch { name: reading.name.to_string(), earlier: index });
                contents.push(Contents { old: &old.kind, new: found, code_page: input.code_page });
                matched = true;
            }
        }

        let reported = !matched
            && (!reading.class_like
                || coclass
                || (earlier.unmarked
                    && matches!(old.kind, EarlierKind::DispatchInterface(_))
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
        } else if enumeration {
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
        .zip(raises)
        .filter(|(class, _)| is_public(&class.kind))
        .map(|(class, &raises)| 2 + usize::from(raises) + class.types.len())
        .sum();
    let new_minor_version = earlier.types.len() - hidden_aliases != expected;
    Ok((Matching { classes, user_types, new_minor_version }, contents))
}
