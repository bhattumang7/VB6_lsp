//! The type library of an ActiveX DLL made of plain `MultiUse` classes, and
//! the resource that carries it.
//!
//! A plain class is public, `MultiUse`, without persistence or data behaviour.
//! Its members are the variables and procedures it declares.

use encoding_rs::Encoding;
use vb6_object::{ObjectBuilder, ObjectError, ResourceId, SectionFlags};
use vb6_typelib::write::{
    build_project_library, write_msft, Class, ClassDeclarations, ClassSettings, CompatibilityInput,
    CompatibleFile, DataBinding, Guid, ImportedLibraries, Instancing, InterfaceRecord,
    LibraryReference, ModuleKind, MsftError, ProcedureDeclaration, Project, ProjectLibraryError,
    UserType, VariableDeclaration,
};

/// What the project file says of the library.
#[derive(Debug, Clone, Copy)]
pub struct LibraryProject<'a> {
    pub name: &'a str,
    pub library_id: [u8; 16],
    /// The `Description` setting, `None` when absent or empty.
    pub description: Option<&'a str>,
    /// The `HelpFile` setting, `None` when absent or empty.
    pub help_file: Option<&'a str>,
    /// The `HelpContextID` setting, zero when absent.
    pub help_context: u32,
}

/// One plain class, in project order.
#[derive(Debug, Clone, Copy)]
pub struct LibraryClass<'a> {
    pub name: &'a str,
    pub class_id: [u8; 16],
    /// Its `VB_Description`, `None` when absent or empty.
    pub description: Option<&'a str>,
    /// Its `VB_HelpID`, zero when absent.
    pub help_context: u32,
    /// All its module variables, private ones included, in declaration order.
    pub variables: &'a [VariableDeclaration],
    /// All its procedures, private ones included, in declaration order.
    pub procedures: &'a [ProcedureDeclaration],
    /// Its `Public Enum`s, in declaration order.
    pub types: &'a [UserType],
}

/// The library file and what each class records of its identifiers.
#[derive(Debug, Clone, PartialEq)]
pub struct PlainLibrary {
    pub project: Project,
    pub records: Vec<InterfaceRecord>,
    pub file: Vec<u8>,
}

#[derive(Debug, Clone, PartialEq)]
pub enum PlainLibraryError {
    /// There is no class to publish.
    NoClass,
    Library(ProjectLibraryError),
    Write(MsftError),
}

/// Builds the library of a project whose object modules are `classes`.
/// `new_guid` supplies the identifiers of the interfaces.
pub fn plain_class_library(
    project: &LibraryProject,
    classes: &[LibraryClass],
    code_page: &'static Encoding,
    new_guid: &mut dyn FnMut() -> Guid,
) -> Result<PlainLibrary, PlainLibraryError> {
    class_library(
        project,
        classes,
        code_page,
        CompatibleFile::None,
        &NoLibraries,
        new_guid,
    )
}

/// [`plain_class_library`] for a project that stays compatible with an earlier
/// component. `imports` supplies the libraries that component's library names.
pub(super) fn class_library(
    project: &LibraryProject,
    classes: &[LibraryClass],
    code_page: &'static Encoding,
    compatible: CompatibleFile,
    imports: &dyn ImportedLibraries,
    new_guid: &mut dyn FnMut() -> Guid,
) -> Result<PlainLibrary, PlainLibraryError> {
    let declarations: Vec<ClassDeclarations> = classes
        .iter()
        .map(|class| ClassDeclarations {
            variables: class.variables.to_vec(),
            procedures: class.procedures.to_vec(),
            ..ClassDeclarations::default()
        })
        .collect();
    let classes: Vec<Class> = classes
        .iter()
        .map(|class| plain_class(class, new_guid()))
        .collect();
    let project = Project {
        name: project.name.to_owned(),
        doc_string: project.description.map(str::to_owned),
        help_context: project.help_context,
        help_file: project.help_file.map(str::to_owned),
        version: (1, 0),
        library_id: Guid(project.library_id),
        library_flags: 0,
        control_project: false,
        single_position_per_class: false,
        classes,
    };
    let input = CompatibilityInput {
        project: &project,
        module_types: &[],
        imported_interface_name: &|_| unreachable!("a plain class implements nothing"),
        code_page,
    };
    let built = build_project_library(&input, &declarations, compatible, &[], imports, new_guid)
    .map_err(PlainLibraryError::Library)?;
    let calls = built.calls.ok_or(PlainLibraryError::NoClass)?;
    let file = write_msft(&calls, code_page).map_err(PlainLibraryError::Write)?;
    Ok(PlainLibrary {
        project: built.project,
        records: built.records,
        file,
    })
}

/// Only an earlier component names other libraries to load.
struct NoLibraries;

impl ImportedLibraries for NoLibraries {
    fn library(&self, _: &LibraryReference) -> Option<Vec<u8>> {
        unreachable!("there is no earlier component")
    }
}

fn plain_class(class: &LibraryClass, interface_id: Guid) -> Class {
    Class {
        name: class.name.to_owned(),
        kind: ModuleKind::Class(ClassSettings {
            instancing: Instancing::MultiUse,
            persistable: false,
            data_binding: DataBinding::None,
            data_source: false,
            transaction: None,
        }),
        doc_string: class.description.map(str::to_owned),
        help_context: class.help_context,
        version: (1, 0),
        class_id: Guid(class.class_id),
        interface_id,
        compatibility: None,
        // Base members are not repeated, so the bases do not enter the library.
        repeat_base_members: false,
        bases: Vec::new(),
        variables: Vec::new(),
        with_events_variables: Vec::new(),
        procedures: Vec::new(),
        events: None,
        implements: Vec::new(),
        types: class.types.to_vec(),
    }
}

/// Adds the library as the program's `TYPELIB` resource: name 1, language 0.
/// It goes in ahead of every other resource.
pub fn add_type_library(object: &mut ObjectBuilder, file: &[u8]) -> Result<(), ObjectError> {
    let resource = object.add_resource(
        SectionFlags(0),
        ResourceId::Name(b"TYPELIB"),
        ResourceId::Number(1),
        ResourceId::Number(0),
    )?;
    object.set_data(resource, file)
}
