//! The library of a project, from the compatibility settings of its project file.
//!
//! A project that is compatible with no component gets new ids and version 1.0. Project
//! compatibility carries over the library id and the class ids, the latter by name, and raises the
//! major version. Binary compatibility carries over everything [`build_compatible_library`] does.

use encoding_rs::Encoding;
use msft_typelib::{TypeInfoEntry, TypeLib};

use super::build::{build_library, is_public};
use super::compat::CompatibilityInput;
use super::names::same_library_name;
use super::compat_build::*;
use super::earlier::{read_earlier_library, EarlierError, ImportedLibraries};
use super::project::*;
use super::signatures::member_signatures;
use crate::pe::type_library_bytes;

/// What the project file asks the library to stay compatible with. The text is the component's
/// path as the project file writes it, relative to the project's folder unless absolute.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum CompatibilityRequest<'a> {
    None,
    Project(&'a str),
    Binary(&'a str),
}

/// The bytes of the component to stay compatible with. They are read before the component is
/// made, which may overwrite that very file.
#[derive(Debug, Clone, Copy)]
pub enum CompatibleFile<'a> {
    None,
    Project(&'a [u8]),
    Binary(&'a [u8]),
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ProjectLibraryError {
    /// Binary compatibility is asked for and no component is named.
    NoCompatibleFile,
    /// The component has no type library that can be loaded, or one that holds no type.
    UnloadableCompatibleFile,
    /// Another project of the group already has the component's library id.
    IdentifierInUse,
    /// The component cannot be read for binary compatibility.
    Earlier(EarlierError),
    Compatible(CompatibleError),
}

impl ProjectLibraryError {
    /// The number VB6 reports for a component it cannot take, ahead of the one that says
    /// compatibility could not be set.
    pub fn number(&self) -> Option<u32> {
        match self {
            ProjectLibraryError::NoCompatibleFile => Some(0x800A_C453),
            ProjectLibraryError::UnloadableCompatibleFile => Some(0x800A_C44F),
            ProjectLibraryError::IdentifierInUse => Some(0x800A_C452),
            ProjectLibraryError::Earlier(_) | ProjectLibraryError::Compatible(_) => None,
        }
    }
}

impl From<CompatibleError> for ProjectLibraryError {
    fn from(error: CompatibleError) -> Self {
        ProjectLibraryError::Compatible(error)
    }
}

/// The leading integer of a setting, zero when it starts with none.
fn leading_number(text: &str) -> i32 {
    let text = text.trim_start_matches([' ', '\t', '\n', '\r', '\x0b', '\x0c']);
    let (negative, digits) = match text.as_bytes().first() {
        Some(b'-') => (true, &text[1..]),
        Some(b'+') => (false, &text[1..]),
        _ => (false, text),
    };
    let value = digits
        .bytes()
        .take_while(u8::is_ascii_digit)
        .fold(0i32, |value, digit| value.wrapping_mul(10).wrapping_add(i32::from(digit - b'0')));
    if negative {
        value.wrapping_neg()
    } else {
        value
    }
}

/// What the `CompatibleMode`, `CompatibleEXE32` and `VersionCompatible32` settings of a project
/// file ask for. Each is `None` when the file does not have the setting.
///
/// `VersionCompatible32` counts only in a file without `CompatibleMode`. A mode other than 1 or 2
/// means no compatibility.
pub fn compatibility_request<'a>(
    mode: Option<&str>,
    compatible_exe: Option<&'a str>,
    version_compatible: Option<&str>,
) -> Result<CompatibilityRequest<'a>, ProjectLibraryError> {
    let mode = match (mode, version_compatible, compatible_exe) {
        (Some(mode), _, _) => leading_number(mode),
        (None, Some(version), Some(_)) if leading_number(version) != 0 => 2,
        _ => 0,
    };
    let path = compatible_exe.filter(|path| !path.is_empty());
    match (mode, path) {
        (1, Some(path)) => Ok(CompatibilityRequest::Project(path)),
        (2, Some(path)) => Ok(CompatibilityRequest::Binary(path)),
        (2, None) => Err(ProjectLibraryError::NoCompatibleFile),
        _ => Ok(CompatibilityRequest::None),
    }
}

/// The name table's place in a library file, the size of an entry before its spelling, and the
/// flag of an entry that is a type's name.
const NAME_SEGMENT: usize = 7;
const NAME_HEADER: usize = 12;
const NAME_OF_A_TYPE: u8 = 0x08;

/// What every compatible component's library says of itself.
struct Compatible<'a> {
    library: TypeLib<'a>,
    id: Guid,
    version: (u16, u16),
}

fn load<'a>(file: &'a [u8], claimed_ids: &[Guid]) -> Result<Compatible<'a>, ProjectLibraryError> {
    let unloadable = ProjectLibraryError::UnloadableCompatibleFile;
    let data = type_library_bytes(file, None).map_err(|_| unloadable.clone())?;
    let library = TypeLib::parse(data).map_err(|_| unloadable.clone())?;
    if library.lib_name().is_none_or(str::is_empty) || library.typeinfo_count() == 0 {
        return Err(unloadable);
    }
    let id = library.lib_guid().map_or(Guid([0; 16]), |id| guid(id.as_bytes()));
    if claimed_ids.contains(&id) {
        return Err(ProjectLibraryError::IdentifierInUse);
    }
    let version = (library.version_major(), library.version_minor());
    Ok(Compatible { library, id, version })
}

fn guid(bytes: &[u8]) -> Guid {
    let mut id = [0; 16];
    id.copy_from_slice(bytes);
    Guid(id)
}

/// The id that looking `name` up in the library gives a class. A name has one entry in the
/// library's name table, which belongs to the first type that used it for itself or for a member:
/// that type's id is found, also when a later type is the one called `name`. Parameters do not
/// claim a name.
fn type_id(library: &TypeLib<'_>, name: &str, code_page: &'static Encoding) -> Option<Guid> {
    let entry = (0..library.typeinfo_count())
        .filter_map(|index| library.typeinfo(index).ok())
        .map(|entry| entry.name_offset())
        .find(|&offset| library.name(offset).is_some_and(|own| same_library_name(own, name, code_page)))?;
    let names = library.segment_data(NAME_SEGMENT)?;
    let header = names.get(usize::try_from(entry).ok()?..)?.get(..NAME_HEADER)?;
    // Only the entry of a type's own name is answered with a type rather than a member of one.
    if header[9] & NAME_OF_A_TYPE == 0 {
        return None;
    }
    let owner = i32::from_le_bytes([header[0], header[1], header[2], header[3]]);
    let owner = usize::try_from(owner).ok()? / TypeInfoEntry::SIZE;
    let id = library.guid(library.typeinfo(owner).ok()?.guid_offset())?;
    Some(guid(id.as_bytes())).filter(|id| *id != Guid([0; 16]))
}

/// The project with the members its classes declare, under ids of its own.
fn declared(
    input: &CompatibilityInput,
    declarations: &[ClassDeclarations],
    new_guid: &mut dyn FnMut() -> Guid,
) -> Result<Project, ProjectLibraryError> {
    assert_eq!(declarations.len(), input.project.classes.len(), "one set of declarations for each class");
    let mut project = input.project.clone();
    for (class, members) in project.classes.iter_mut().zip(declarations) {
        let found = member_signatures(&members.variables, &members.procedures, &members.events)
            .map_err(CompatibleError::Signature)?;
        class.variables = found.variables;
        class.with_events_variables = found.with_events_variables;
        class.procedures = found.procedures;
        class.events = (!found.events.is_empty()).then(|| EventSet {
            id: class.events.as_ref().map_or_else(&mut *new_guid, |set| set.id),
            events: found.events,
        });
    }
    Ok(project)
}

fn finish(project: Project, new_guid: &mut dyn FnMut() -> Guid) -> Result<CompatibleBuild, ProjectLibraryError> {
    let records = project
        .classes
        .iter()
        .map(|class| match is_public(&class.kind) {
            true => InterfaceRecord {
                interface_ids: vec![class.interface_id],
                source_ids: class.events.iter().map(|set| set.id).collect(),
            },
            false => InterfaceRecord::default(),
        })
        .collect();
    let calls = build_library(&project, new_guid).map_err(CompatibleError::Build)?;
    Ok(CompatibleBuild { project, records, calls })
}

/// Builds the library of a project.
///
/// `input.project` describes the project as if it were new: its library id is a new one, its
/// version 1.0, and each class has ids of its own and takes its members from `declarations`.
/// `claimed_ids` are the library ids the other projects of the group took from their compatible
/// components. `imports` is used for binary compatibility only.
pub fn build_project_library(
    input: &CompatibilityInput,
    declarations: &[ClassDeclarations],
    compatible: CompatibleFile,
    claimed_ids: &[Guid],
    imports: &dyn ImportedLibraries,
    new_guid: &mut dyn FnMut() -> Guid,
) -> Result<CompatibleBuild, ProjectLibraryError> {
    match compatible {
        CompatibleFile::None => {
            let project = declared(input, declarations, new_guid)?;
            finish(project, new_guid)
        }
        CompatibleFile::Project(file) => {
            let found = load(file, claimed_ids)?;
            let mut project = declared(input, declarations, new_guid)?;
            project.library_id = found.id;
            project.version = (found.version.0.wrapping_add(1), 0);
            for class in &mut project.classes {
                if let Some(id) = type_id(&found.library, &class.name, input.code_page) {
                    class.class_id = id;
                }
            }
            finish(project, new_guid)
        }
        CompatibleFile::Binary(file) => {
            let found = load(file, claimed_ids)?;
            let earlier = read_earlier_library(file, imports, input.code_page).map_err(ProjectLibraryError::Earlier)?;
            let mut project = input.project.clone();
            project.library_id = found.id;
            project.version = found.version;
            let input = CompatibilityInput {
                project: &project,
                module_types: input.module_types,
                imported_interface_name: input.imported_interface_name,
                code_page: input.code_page,
            };
            Ok(build_compatible_library(&input, declarations, &earlier, new_guid)?)
        }
    }
}
