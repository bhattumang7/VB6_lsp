//! A library that stays binary compatible with an earlier version of the project.
//!
//! Types are matched first. Then each class in turn has the members of its interface, of its
//! event set and of its enums and records compared, and takes over identifiers. A class whose
//! interface or events changed gets a new interface id; the earlier ones are published as
//! aliases of the new interface.

use super::build::{build_library, is_public, BuildError};
use super::calls::LibraryCall;
use super::compat::*;
use super::names::same_identifier;
use super::project::*;
use super::signatures::*;

/// The member declarations of one class.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct ClassDeclarations {
    pub variables: Vec<VariableDeclaration>,
    pub procedures: Vec<ProcedureDeclaration>,
    pub events: Vec<EventDeclaration>,
}

/// The ids the component records for a class, for a later version to stay compatible with.
/// Both are empty for a class that is not published.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct InterfaceRecord {
    /// The ids of the default interface, the current one last.
    pub interface_ids: Vec<Guid>,
    /// The ids of the event set, the current one last.
    pub source_ids: Vec<Guid>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct CompatibleBuild {
    /// The project with the ids, versions and signatures it is published with.
    pub project: Project,
    /// One for each class, in order.
    pub records: Vec<InterfaceRecord>,
    /// As [`build_library`] gives them.
    pub calls: Option<Vec<LibraryCall>>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum CompatibleError {
    Compatibility(CompatibilityError),
    Signature(SignatureError),
    Build(BuildError),
}

impl From<CompatibilityError> for CompatibleError {
    fn from(error: CompatibilityError) -> Self {
        CompatibleError::Compatibility(error)
    }
}

fn dispatch(earlier: &EarlierLibrary, index: u32) -> &EarlierDispatch {
    match &earlier.types[index as usize].kind {
        EarlierKind::DispatchInterface(found) => found,
        other => unreachable!("an interface is continued by an interface, not by {other:?}"),
    }
}

/// The recorded ids, the last of them replaced by the id the type itself has.
fn recorded(ids: Option<&Vec<Guid>>, own: Guid) -> Vec<Guid> {
    let mut ids = ids.cloned().unwrap_or_default();
    ids.pop();
    ids.push(own);
    ids
}

/// Builds the library of a project that is compatible with `earlier`.
///
/// `input.project` describes the new version as if it had no earlier one: each class carries
/// ids of its own, and its members are taken from `declarations` (one entry for each class,
/// in order) instead. `new_guid` supplies the other ids that are needed.
pub fn build_compatible_library(
    input: &CompatibilityInput,
    declarations: &[ClassDeclarations],
    earlier: &EarlierLibrary,
    new_guid: &mut dyn FnMut() -> Guid,
) -> Result<CompatibleBuild, CompatibleError> {
    assert_eq!(declarations.len(), input.project.classes.len(), "one set of declarations for each class");
    let raises: Vec<bool> = declarations.iter().map(|declared| !declared.events.is_empty()).collect();
    let (matching, contents) = match_type_names(input, &raises, earlier)?;
    let mut project = input.project.clone();
    let mut records = vec![InterfaceRecord::default(); project.classes.len()];
    let mut changed_library = matching.new_minor_version;

    for (index, (class, declared)) in project.classes.iter_mut().zip(declarations).enumerate() {
        let matched = &matching.classes[index];
        let interface = matched.interface.map(|(at, id)| (at, id, dispatch(earlier, at)));
        let events = matched.events.as_ref().map(|(at, ids)| {
            let old = &earlier.types[*at as usize];
            (ids, old.id, dispatch(earlier, *at))
        });
        let broken = interface.is_some_and(|(_, _, old)| old.broken_reference)
            || events.is_some_and(|(_, _, old)| old.broken_reference);
        if broken {
            return Err(CompatibilityError::UnresolvedReference.into());
        }
        let members = EarlierMembers {
            interface_size: interface.map_or(0, |(_, _, old)| old.size),
            interface: interface.map_or_else(Vec::new, |(_, _, old)| old.members.clone()),
            events: events.map_or_else(Vec::new, |(_, _, old)| old.members.clone()),
        };
        let found = continued_signatures(
            &format!("_{}", class.name),
            &format!("__{}", class.name),
            &declared.variables,
            &declared.procedures,
            &declared.events,
            &members,
            input.code_page,
            &|a, b| same_named_type(a, b, input.code_page),
        )
        .map_err(|error| match error {
            ContinueError::Signature(error) => CompatibleError::Signature(error),
            ContinueError::Compatibility(error) => CompatibleError::Compatibility(error),
        })?;

        let mut gained_constants = false;
        let own_types = &input.project.classes[index].types;
        for content in contents.iter().filter(|c| own_types.iter().any(|own| std::ptr::eq(own, c.new))) {
            gained_constants |= content.compare()?;
        }

        class.variables = found.signatures.variables;
        class.with_events_variables = found.signatures.with_events_variables;
        class.procedures = found.signatures.procedures;
        let event_set = (!found.signatures.events.is_empty()).then(|| EventSet {
            id: class.events.as_ref().map_or_else(&mut *new_guid, |set| set.id),
            events: found.signatures.events,
        });
        class.events = event_set;
        for user in &mut class.types {
            let name = &user.name;
            if let Some(kept) = matching.user_types.iter().find(|kept| same_identifier(&kept.name, name, input.code_page)) {
                user.id = Some(earlier.types[kept.earlier as usize].id);
            }
        }
        if !is_public(&class.kind) {
            continue;
        }

        let changed = (interface.is_some() && found.interface_grown)
            || (events.is_some() && found.events_grown)
            || gained_constants;
        changed_library |= changed;
        if let Some((_, coclass)) = matched.coclass {
            class.class_id = coclass;
        }
        // The ids are only held on to when the earlier class is continued as a whole. A coclass
        // continued without its interface passes on the class id alone.
        let keep = matched.coclass.is_some() && interface.is_some() && !changed;
        let mut old_ids = Vec::new();
        if let Some((position, id, old)) = interface {
            let mut ids = recorded(old.interface_ids.as_ref(), id);
            if keep {
                class.interface_id = id;
                ids.pop();
            } else {
                class.interface_id = new_guid();
            }
            old_ids = ids;
            class.compatibility = Some(Compatibility { position, old_interface_ids: old_ids.clone() });
            class.version = (old.version.0, old.version.1.wrapping_add(u16::from(changed)));
        }
        records[index].interface_ids = old_ids;
        records[index].interface_ids.push(class.interface_id);

        if let Some(set) = &mut class.events {
            let mut ids = match events {
                Some((recorded_ids, id, _)) => recorded(Some(recorded_ids), id),
                None => Vec::new(),
            };
            match ids.last() {
                Some(&last) if keep => set.id = last,
                Some(_) => {
                    set.id = new_guid();
                    ids.push(set.id);
                }
                None => ids.push(set.id),
            }
            records[index].source_ids = ids;
        }
    }

    if changed_library {
        project.version.1 = project.version.1.wrapping_add(1);
    }
    let calls = build_library(&project, new_guid).map_err(CompatibleError::Build)?;
    Ok(CompatibleBuild { project, records, calls })
}
