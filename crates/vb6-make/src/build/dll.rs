//! An ActiveX DLL. One is made of a single public `MultiUse` class: its type library, and
//! what registering it needs.

use std::cell::Cell;
use std::fs;

use vb6_compile::{class_enum_types, class_member_declarations, CompileError, ModuleSource};
use vb6_formats::res::{ResourceEntry, ResourceId, ResourceType};
use vb6_formats::vbp::CompatibilityMode;
use vb6_typelib::write::{
    CompatibleFile, Guid, ImportedLibraries, LibraryReference, UserTypeBody, Visibility,
};

use super::compatibility::Compatible;
use super::project::{Module, Project};
use super::public_items::{class_help, is_creatable_class, is_public_class};
use super::type_library::{class_library, LibraryClass, LibraryProject, PlainLibrary};
use super::{BuildError, BuildInput, Unsupported};
use crate::settings::{leading_number, ProjectSettings};

#[path = "name_spelling.rs"]
mod name_spelling;

/// What the class adds to an ActiveX DLL.
pub(super) struct Server {
    pub library: PlainLibrary,
    pub class_name: String,
    pub class_id: [u8; 16],
    /// The class's default interface, which the library and the program both name.
    pub interface_id: [u8; 16],
    /// The class's position among the project's modules.
    pub module_index: u16,
    /// The class's `VB_Description`, which its registration also holds.
    pub description: Option<String>,
}

/// Whether a class module is one other programs can create.
pub(super) fn is_creatable_component(module: &Module) -> bool {
    let Module { context, arena, top, class, .. } = module;
    *class && is_public_class(context, arena, top) && is_creatable_class(context, arena, top)
}

fn refuse<T>(part: Unsupported, name: impl Into<String>) -> Result<T, BuildError> {
    Err(BuildError::Unsupported { part, name: name.into() })
}

/// Notes that an earlier component's library names a type of another library.
/// Finding that library is not supported.
#[derive(Default)]
struct UnreadImports {
    asked: Cell<bool>,
}

impl ImportedLibraries for UnreadImports {
    fn library(&self, _: &LibraryReference) -> Option<Vec<u8>> {
        self.asked.set(true);
        None
    }
}

/// Whether the file is a 16-bit executable.
fn is_16_bit(file: &[u8]) -> bool {
    let header = file
        .get(0x3C..0x40)
        .and_then(|bytes| bytes.try_into().ok())
        .map(|bytes| u32::from_le_bytes(bytes) as usize);
    file.starts_with(b"MZ")
        && header.and_then(|at| file.get(at..at.checked_add(2)?)) == Some(b"NE")
}

/// Whether a class header has a `MultiUse` line. The header's other lines have been checked
/// when the module was read.
pub(super) fn header_says_multi_use(source: &[u8]) -> bool {
    String::from_utf8_lossy(source)
        .lines()
        .map(str::trim)
        .take_while(|line| !line.eq_ignore_ascii_case("END"))
        .any(|line| {
            line.split_once('=')
                .is_some_and(|(key, _)| key.trim().eq_ignore_ascii_case("MultiUse"))
        })
}

/// Binding errors of a module are reported as those of its source.
fn compile_error(error: CompileError) -> BuildError {
    match error {
        CompileError::Binding { module, diagnostics } => {
            BuildError::Source { module, errors: diagnostics }
        }
        other => BuildError::Compile(other),
    }
}

/// The one class of the DLL.
fn server_class(modules: &[Module]) -> Result<&Module, BuildError> {
    if let Some(module) = modules.iter().find(|module| !module.class) {
        return refuse(Unsupported::ServerStandardModule, &module.name);
    }
    for module in modules {
        let Module { context, arena, top, name, .. } = module;
        if !is_public_class(context, arena, top) {
            return refuse(Unsupported::ServerPrivateClass, name);
        }
        if !is_creatable_class(context, arena, top) {
            return refuse(Unsupported::ServerUncreatableClass, name);
        }
    }
    match modules {
        [module] => Ok(module),
        [_, second, ..] => refuse(Unsupported::ServerSeveralClasses, &second.name),
        // A DLL without a class has nothing to create, which is refused earlier.
        [] => refuse(Unsupported::ServerUncreatableClass, ""),
    }
}

/// Refuses what a DLL is not made with, and builds its type library.
pub(super) fn server(
    input: &BuildInput,
    project: &Project,
    settings: &ProjectSettings,
    modules: &[Module],
    resources: &[ResourceEntry],
    compatible: Option<&Compatible>,
) -> Result<Server, BuildError> {
    let class = server_class(modules)?;
    let source = fs::read(&class.path)
        .map_err(|error| BuildError::Read { path: class.path.clone(), error })?;
    if !header_says_multi_use(&source) {
        return refuse(Unsupported::ServerClassInstancing, &class.name);
    }
    if class.name.eq_ignore_ascii_case(&project.file.name) {
        return refuse(Unsupported::ServerClassNamedAsProject, &class.name);
    }
    let text = |key: &str| project.text.value(key).filter(|value| !value.is_empty());
    if settings.server_support_files {
        return refuse(Unsupported::ServerSupportFiles, "");
    }
    if settings.require_license_key {
        return refuse(Unsupported::ServerLicenseKey, "");
    }
    let takes_library_place = |entry: &ResourceEntry| {
        matches!(&entry.resource_type, ResourceType::Named(name) if name.eq_ignore_ascii_case("TYPELIB"))
            && entry.name == ResourceId::Id(1)
            && entry.language_id == 0
    };
    if resources.iter().any(takes_library_place) {
        return refuse(Unsupported::ServerTypeLibraryResource, "");
    }

    let new_identifier = || (input.new_identifier)().ok_or(BuildError::NoIdentifier);
    let library_id = input.library_id.ok_or(BuildError::NoIdentifier)?;
    let class_id = new_identifier()?;
    let mut failed = false;
    let help = class_help(&class.context, &class.arena, &class.top);
    let module = ModuleSource {
        name: &class.name,
        context: &class.context,
        arena: &class.arena,
        top: &class.top,
        spans: &class.spans,
        visibility: &class.visibility,
        method_count: class.method_count,
    };
    let qualified = class.friend_procedures || class.static_procedures;
    let members = class_member_declarations(&module, qualified)
    .map_err(compile_error)?;
    let types = class_enum_types(&module).map_err(compile_error)?;
    let text_of_class = input.code_page.decode_without_bom_handling(&source).0;
    // The names other programs see: those of the `Public` members and of their parameters.
    let variables = members
        .variables
        .iter()
        .filter(|variable| variable.visibility == Visibility::Public)
        .map(|variable| &variable.name);
    let procedures = members
        .procedures
        .iter()
        .filter(|procedure| procedure.visibility == Visibility::Public)
        .flat_map(|procedure| {
            let parameters = procedure.params.iter().map(|parameter| &parameter.name);
            std::iter::once(&procedure.name).chain(parameters)
        });
    let respelled = variables
        .chain(procedures)
        .chain(types.iter().flat_map(|declared| {
            let members = match &declared.body {
                UserTypeBody::Enum(members) => members.iter().map(|(name, _)| name).collect(),
                UserTypeBody::Record(_) => Vec::new(),
            };
            std::iter::once(&declared.name).chain(members)
        }))
        .find(|name| !name_spelling::written_only_as(&text_of_class, name));
    if let Some(name) = respelled {
        return refuse(Unsupported::ServerNameSpelling, name);
    }
    // Read before anything is written: the output may be that very file.
    let earlier = compatible
        .map(|compatible| {
            let path = &compatible.path;
            let file = fs::read(path)
                .map_err(|error| BuildError::Read { path: path.clone(), error })?;
            if is_16_bit(&file) {
                return refuse(Unsupported::CompatibleComponent, path.to_string_lossy());
            }
            Ok((compatible, file))
        })
        .transpose()?;
    let compatible_file = match &earlier {
        None => CompatibleFile::None,
        Some((compatible, file)) => match compatible.mode {
            CompatibilityMode::Project => CompatibleFile::Project(file),
            CompatibilityMode::Binary => CompatibleFile::Binary(file),
            CompatibilityMode::NoCompatibility => unreachable!("no component is kept for it"),
        },
    };
    let imports = UnreadImports::default();
    let library = class_library(
        &LibraryProject {
            name: &project.file.name,
            library_id,
            description: text("Description"),
            help_file: text("HelpFile"),
            help_context: text("HelpContextID").map_or(0, |value| leading_number(value) as u32),
        },
        &[LibraryClass {
            name: &class.name,
            class_id,
            description: help.description.as_deref(),
            help_context: help.help_context,
            variables: &members.variables,
            procedures: &members.procedures,
            types: &types,
        }],
        input.code_page,
        compatible_file,
        &imports,
        &mut || {
            Guid((input.new_identifier)().unwrap_or_else(|| {
                failed = true;
                [0; 16]
            }))
        },
    );
    // The identifiers come first: without them there is no library to speak of.
    if failed {
        return Err(BuildError::NoIdentifier);
    }
    if let Some((compatible, _)) = earlier.as_ref().filter(|_| imports.asked.get()) {
        return refuse(Unsupported::CompatibleComponent, compatible.path.to_string_lossy());
    }
    let library = library.map_err(BuildError::TypeLibrary)?;
    let [record] = &library.records[..] else {
        unreachable!("one record for the one class");
    };
    let ([Guid(interface_id)], []) = (&record.interface_ids[..], &record.source_ids[..]) else {
        return refuse(Unsupported::ServerEarlierInterfaces, &class.name);
    };
    let interface_id = *interface_id;
    // The component's own identifier for the class stays.
    let Guid(class_id) = library.project.classes[0].class_id;
    Ok(Server {
        class_name: class.name.clone(),
        class_id,
        interface_id,
        // There is one module.
        module_index: 0,
        description: help.description,
        library,
    })
}

#[cfg(test)]
#[path = "tests/dll.rs"]
mod tests;
