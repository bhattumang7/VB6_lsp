//! Compiles the modules, adds what starts the program and its resources, and links.

use std::fs;
use std::path::Path;

use encoding_rs::Encoding;
use vb6_build::object_file_name;
use vb6_compile::{
    compile_project_with_classes, procedure_stub, ClassIdentity, ClassModule, CompileError,
    ModuleSource, ProcedureKind, ProjectFacts, ProjectSource,
    ReferencedLibrary,
   
};
use vb6_formats::res::{ResourceEntry, ResourceType};
use vb6_formats::vbp::{ProjectType, TypeLibReference};
use vb6_image::{ProcCode, PROJECT_HEADER_LEN};
use vb6_object::{ObjectBuilder, ObjectError, ResourceId, SectionFlags, SectionId};

use super::compatibility::Compatible;
use super::dll;
use super::link_program::{link_program, OutputFile};
use super::project::{Module, Project};
use super::public_items::is_public_class;
use super::type_library::add_type_library;
use super::{BuildError, BuildInput, Unsupported};
use crate::icon::{icon_resources, IconIds};
use crate::options::BuildOptions;
use crate::program::{
    header_help_file, place_program, registration_data, registration_data_with_classes,
    ClassRegistration, Names, ProgramError, ProgramInput, Registration, TypeLibrary,
};
use crate::settings::{is_in_process, leading_number, ProjectSettings};
use crate::user_resources::user_resources;
use crate::version::{version_resource, VersionDetails};

/// Section flags of the resources of the project's resource file and of the version.
const USER_RESOURCE: u32 = 2;
/// The first of the two locales in the project tables, whatever the user's is.
const ENGLISH_US: u32 = 0x409;

/// Names go to the object file in the code page it is written with.
fn add_resource(
    object: &mut ObjectBuilder,
    entry: &ResourceEntry,
    code_page: &'static Encoding,
) -> Result<(), ObjectError> {
    let type_name = match &entry.resource_type {
        ResourceType::Named(name) => Some(code_page.encode(name).0),
        _ => None,
    };
    let kind = match &type_name {
        Some(name) => ResourceId::Name(name),
        None => ResourceId::Number(entry.resource_type.to_id().unwrap_or_default()),
    };
    let encoded = match &entry.name {
        vb6_formats::res::ResourceId::Id(_) => None,
        vb6_formats::res::ResourceId::Name(name) => Some(code_page.encode(name).0),
    };
    let name = match (&entry.name, &encoded) {
        (vb6_formats::res::ResourceId::Id(id), _) => ResourceId::Number(*id),
        (_, encoded) => ResourceId::Name(encoded.as_deref().unwrap_or_default()),
    };
    let language = ResourceId::Number(entry.language_id);
    let section = object.add_resource(SectionFlags(USER_RESOURCE), kind, name, language)?;
    object.set_data(section, &entry.data)
}

#[allow(clippy::too_many_arguments)]
pub(super) fn make(
    input: &BuildInput,
    project: &Project,
    settings: &ProjectSettings,
    options: &BuildOptions,
    title: &str,
    modules: &[Module],
    sub_main: Option<String>,
    compatible: Option<&Compatible>,
) -> Result<Vec<OutputFile>, BuildError> {
    let code_page = input.code_page;
    let encode = |text: &str| {
        let (bytes, _, lossy) = code_page.encode(text);
        if lossy {
            return Err(BuildError::Name(text.to_owned()));
        }
        Ok(bytes.into_owned())
    };
    let optional = |key: &str| project.text.value(key).filter(|v| !v.is_empty()).map(encode).transpose();

    let resources = match &settings.resource_file {
        Some(name) => {
            let path = project.directory_path(&input.project_path, name);
            let data = fs::read(&path).map_err(|error| BuildError::Read { path, error })?;
            user_resources(&data).map_err(BuildError::Resources)?
        }
        None => Vec::new(),
    };
    // Checked here so that placing the program cannot fail on the icon.
    icon_resources(&input.default_icon, &mut IconIds::default()).map_err(BuildError::Icon)?;

    let output_stem = options.output.file_stem().unwrap_or_default().to_string_lossy();
    let project_name = encode(&project.file.name)?;
    let help_file = optional("HelpFile")?;
    let sub_main = sub_main
        .map(|module| {
            let code = ProcCode { section: SectionId::UNINITIALIZED, code_len: 0 };
            let module = encode(&module)?;
            let stub = procedure_stub(&module, b"Main", ProcedureKind::Sub, code_page, code);
            Ok::<_, BuildError>(stub.name.unwrap_or_default())
        })
        .transpose()?;
    let description = optional("Description")?;
    let server = match project.file.project_type {
        ProjectType::OleDll => {
            Some(dll::server(input, project, settings, modules, &resources, compatible)?)
        }
        _ => None,
    };
    let registration_input = Registration {
        kind: project.file.project_type,
        project_name: &project_name,
        description: description.as_deref(),
        help_file: help_file.as_deref(),
        library: match &server {
            // A compatible component passes its library's identifier and version on.
            Some(server) => TypeLibrary {
                id: server.library.project.library_id.0,
                major: server.library.project.version.0,
                minor: server.library.project.version.1,
                ..type_library(input, project.file.project_type)
            },
            None => type_library(input, project.file.project_type),
        },
        code_page,
    };
    let registration = match &server {
        Some(server) => {
            let name = encode(&server.class_name)?;
            let class_description = server.description.as_deref().map(encode).transpose()?;
            let interfaces = [server.interface_id];
            let class = ClassRegistration::plain_multi_use(
                &name,
                class_description.as_deref(),
                server.class_id,
                &interfaces,
                &[],
                server.module_index,
            );
            registration_data_with_classes(&registration_input, &[class])
        }
        None => registration_data(&registration_input),
    };
    let program = ProgramInput {
        kind: project.file.project_type,
        settings: settings.clone(),
        require_license_key: settings.require_license_key,
        remove_unused_control_info: project.file.compatibility.remove_unused_control_info,
        language: input.language.clone(),
        names: Names {
            base_name: encode(&output_stem)?,
            title: encode(title)?,
            help_file: header_help_file(help_file.as_deref().unwrap_or_default(), code_page).to_vec(),
            project_name: project_name.clone(),
        },
        sub_main,
        project_info: None,
        registration,
        icon: input.default_icon.clone(),
        used_builtin_controls: 0,
        dispatch_slots: 0,
        components: Vec::new(),
        modules: Vec::new(),
    };
    let version = version_resource(&VersionDetails {
        numbers: settings.version,
        strings: &settings.version_strings,
        title,
        output: &options.output,
        in_process: is_in_process(project.file.project_type),
        self_registering: modules.iter().any(|module| {
            module.class && is_public_class(&module.context, &module.arena, &module.top)
        }),
        language_id: input.environment_language,
    });

    // The order of the references is the order their names are looked for in.
    let references = project
        .file
        .references
        .iter()
        .map(|reference| match reference {
            TypeLibReference::Compiled { guid, major, .. } => {
                ReferencedLibrary::from_type_library(guid, *major)
            }
            TypeLibReference::Subproject { .. } => ReferencedLibrary::Unknown,
        })
        .collect();

    let source = ProjectSource {
        facts: ProjectFacts {
            name: project_name,
            description,
            help_file,
            help_context: project.text.value("HelpContextID").map_or(0, |v| leading_number(v) as u32),
            id: input.project_id.unwrap_or_default(),
            table_option: is_in_process(project.file.project_type),
            lcid: ENGLISH_US,
            second_lcid: input.lcid,
        },
        code_page,
        code_page_id: input.code_page_id,
        header: [0; PROJECT_HEADER_LEN],
        references,
        modules: modules
            .iter()
            .map(|module| ModuleSource {
                name: &module.name,
                context: &module.context,
                arena: &module.arena,
                top: &module.top,
                spans: &module.spans,
                visibility: &module.visibility,
                method_count: module.method_count,
            })
            .collect(),
    };

    // The locals of a `Static` procedure are not compiled as `Static` ones.
    if let Some(module) = modules.iter().find(|module| !module.class && module.static_procedures) {
        let (part, name) = (Unsupported::StaticProcedure, module.name.clone());
        return Err(BuildError::Unsupported { part, name });
    }

    let new_identifier = || (input.new_identifier)().ok_or(BuildError::NoIdentifier);
    let classes = modules
        .iter()
        .enumerate()
        .filter(|(_, module)| module.class)
        .map(|(module, _)| {
            let identity = ClassIdentity {
                build_id: new_identifier()?,
                // The library of a DLL has named the interface of its class already.
                interface_id: match &server {
                    Some(server) => server.interface_id,
                    None => new_identifier()?,
                },
            };
            let Module { friend_procedures, static_procedures, .. } = modules[module];
            let has_qualified_procedures = friend_procedures || static_procedures;
            Ok(ClassModule { module, identity, has_qualified_procedures })
        })
        .collect::<Result<Vec<_>, BuildError>>()?;

    let object_name = object_name(&options.output)?;
    let object = compile_project_with_classes(
        source,
        &classes,
        |object, root| {
            // The type library goes ahead of every other resource.
            if let Some(server) = &server {
                add_type_library(object, &server.library.file)?;
            }
            for entry in &resources {
                add_resource(object, entry, code_page)?;
            }
            let program = ProgramInput { project_info: Some(root), ..program };
            place_program(object, &program).map_err(|error| match error {
                ProgramError::Object(error) => error,
                ProgramError::Icon(_) => unreachable!("the icon was read before"),
            })?;
            add_resource(object, &version, code_page)
        },
        &encode(&object_name)?,
        input.timestamp,
    )
    .map_err(|error| match error {
        CompileError::Binding { module, diagnostics } => {
            BuildError::Source { module, errors: diagnostics }
        }
        other => BuildError::Compile(other),
    })?;

    link_program(project.file.project_type, options, object_name, object, input.timestamp)
        .map_err(BuildError::Link)
}

/// The attributes of the project's type library when no compatible component
/// supplies them: a new identifier and the first version.
fn type_library(input: &BuildInput, kind: ProjectType) -> TypeLibrary {
    let flags = match kind {
        ProjectType::Control => unimplemented!("the type library flags of a control project"),
        _ => 0,
    };
    TypeLibrary { id: input.library_id.unwrap_or_default(), major: 1, minor: 0, flags }
}

/// The first unused object file name beside the output.
fn object_name(output: &Path) -> Result<String, BuildError> {
    let file = output.file_name().unwrap_or_default().to_string_lossy().into_owned();
    let mut directory = output.parent().unwrap_or(Path::new("")).to_string_lossy().into_owned();
    directory.push(std::path::MAIN_SEPARATOR);
    let exists = |name: &[u8]| Path::new(&String::from_utf8_lossy(name).into_owned()).exists();
    let name = object_file_name(file.as_bytes(), directory.as_bytes(), exists)
        .map_err(BuildError::ObjectName)?;
    Ok(String::from_utf8_lossy(&name).into_owned())
}
