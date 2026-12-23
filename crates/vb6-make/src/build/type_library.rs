//! The type library of an ActiveX DLL made of plain `MultiUse` classes, and
//! the resource that carries it.
//!
//! A plain class is public, `MultiUse`, without persistence or data behaviour,
//! and declares nothing.

use encoding_rs::Encoding;
use vb6_object::{ObjectBuilder, ObjectError, ResourceId, SectionFlags};
use vb6_typelib::write::{
    build_library, write_msft, BuildError as LibraryError, Class, ClassSettings, DataBinding, Guid,
    Instancing, InterfaceRecord, ModuleKind, MsftError, Project,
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
    /// How this project setting enters the library is not implemented.
    Setting(&'static str),
    Library(LibraryError),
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
    let setting = [
        ("Description", project.description.is_some()),
        ("HelpFile", project.help_file.is_some()),
        ("HelpContextID", project.help_context != 0),
    ]
    .into_iter()
    .find_map(|(name, present)| present.then_some(name));
    if let Some(name) = setting {
        return Err(PlainLibraryError::Setting(name));
    }

    let classes: Vec<Class> = classes
        .iter()
        .map(|class| plain_class(class, new_guid()))
        .collect();
    let records = classes
        .iter()
        .map(|class| InterfaceRecord {
            interface_ids: vec![class.interface_id],
            source_ids: Vec::new(),
        })
        .collect();
    let project = Project {
        name: project.name.to_owned(),
        doc_string: None,
        help_context: 0,
        help_file: None,
        version: (1, 0),
        library_id: Guid(project.library_id),
        library_flags: 0,
        control_project: false,
        single_position_per_class: false,
        classes,
    };
    let calls = build_library(&project, new_guid)
        .map_err(PlainLibraryError::Library)?
        .ok_or(PlainLibraryError::NoClass)?;
    let file = write_msft(&calls, code_page).map_err(PlainLibraryError::Write)?;
    Ok(PlainLibrary {
        project,
        records,
        file,
    })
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
        doc_string: None,
        help_context: 0,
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
        types: Vec::new(),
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
