//! The part of a program the runtime starts from: the start-up code, the
//! program header with its tables, and a library's exports.
//!
//! * [`ProgramInput`] — what the build supplies.
//! * [`place_program`] — puts the sections into the object file.

mod class_records;
mod components;
mod entry;
mod header;
mod objects;
mod plain_class;
mod plain_form;
mod record;
mod registration;

use std::fmt;

use vb6_formats::res::{ResourceEntry, ResourceType};
use vb6_formats::vbp::ProjectType;
use vb6_object::{Anchor, ObjectBuilder, ObjectError, ResourceId, SectionFlags, SectionId};

pub use class_records::{class_flags, registration_data_with_classes, ClassRegistration, LicenceKey};
pub use components::{
    component_record, component_table, parameter_names, ClassOrigin, ComponentClass, DataSource, Event,
    Licensing, ProcedureNames, Visibility, DATA_SOURCE_INTERFACES,
};
pub use entry::{executable_entry, library_entry, library_stubs, ordinals, LibraryState, LibraryStubs};
pub use header::{
    builtin_control_mask, encode_header, flags, Header, Language, Names, Tables,
    HEADER_LENGTH, PROJECT_NAME_LENGTH,
};
pub use objects::{
    object_table, DesignedModule, Guid, ModuleKind, ToolboxBitmap, UserControl, OBJECT_RECORD_LENGTH,
};
pub use plain_form::PlainFormError;
pub use record::{Fixup, Record, Reference};
pub use registration::{header_help_file, registration_data, Registration, TypeLibrary};

use crate::icon::{icon_resources, IconError, IconIds};
use crate::settings::{is_in_process, ProjectSettings};

/// Flags of the sections.
pub mod section_flags {
    pub const DATA: u32 = 0x21;
    pub const ENTRY: u32 = 0x31;
    pub const REGISTRATION: u32 = 0x31;
    pub const LIBRARY_STUBS: u32 = 0x01;
    pub const MODULE_DATA: u32 = 0x11;
    pub const STARTUP_MODULE_DATA: u32 = 0x31;
    pub const RESOURCE: u32 = 0;
}

const BITMAP_RESOURCE: u16 = 2;
const ICON_RESOURCE: u16 = 3;
const GROUP_ICON_RESOURCE: u16 = 14;

/// Everything the program's start-up data is made from.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ProgramInput {
    pub kind: ProjectType,
    pub settings: ProjectSettings,
    pub require_license_key: bool,
    pub remove_unused_control_info: bool,
    pub language: Language,
    pub names: Names,
    /// The link name of `Sub Main`, if the program has one.
    pub sub_main: Option<Vec<u8>>,
    /// The section with the compiler's project information, if it made one.
    pub project_info: Option<SectionId>,
    /// The registration data the compiler made for the program's classes.
    pub registration: Vec<u8>,
    /// The application's icon; used by programs that are not libraries.
    pub icon: Vec<u8>,
    /// Built-in control classes the forms use, one bit per class index.
    pub used_builtin_controls: u64,
    /// The largest number of dispatch slots a loaded class needs.
    pub dispatch_slots: u16,
    /// In the project's order of references.
    pub components: Vec<ComponentClass>,
    /// In the project's order of modules.
    pub modules: Vec<DesignedModule>,
}

/// Where the parts were put.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ProgramSections {
    pub entry: SectionId,
    pub object_table: SectionId,
    pub component_table: SectionId,
    pub header: SectionId,
    pub registration: SectionId,
    /// A library's export stubs.
    pub stubs: Option<SectionId>,
    /// The data section of each module.
    pub modules: Vec<SectionId>,
}

#[derive(Debug)]
pub enum ProgramError {
    Object(ObjectError),
    Icon(IconError),
}

impl fmt::Display for ProgramError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            ProgramError::Object(error) => write!(f, "{error:?}"),
            ProgramError::Icon(error) => write!(f, "{error:?}"),
        }
    }
}

impl std::error::Error for ProgramError {}

impl From<ObjectError> for ProgramError {
    fn from(error: ObjectError) -> Self {
        ProgramError::Object(error)
    }
}

impl From<IconError> for ProgramError {
    fn from(error: IconError) -> Self {
        ProgramError::Icon(error)
    }
}

fn add_resource(object: &mut ObjectBuilder, kind: u16, name: u16, data: &[u8]) -> Result<(), ObjectError> {
    let section = object.add_resource(
        SectionFlags(section_flags::RESOURCE),
        ResourceId::Number(kind),
        ResourceId::Number(name),
        ResourceId::Number(0),
    )?;
    object.set_data(section, data)
}

fn add_icon(object: &mut ObjectBuilder, icon: &[u8], ids: &mut IconIds) -> Result<(), ProgramError> {
    for ResourceEntry { resource_type, name, data, .. } in icon_resources(icon, ids)? {
        let kind = match resource_type {
            ResourceType::Icon => ICON_RESOURCE,
            ResourceType::GroupIcon => GROUP_ICON_RESOURCE,
            other => unreachable!("an icon holds no {other:?} resource"),
        };
        let vb6_formats::res::ResourceId::Id(name) = name else {
            unreachable!("icon resources are numbered");
        };
        add_resource(object, kind, name, &data)?;
    }
    Ok(())
}

fn add_section(object: &mut ObjectBuilder, flags: u32) -> SectionId {
    object.add_section(SectionFlags(flags))
}

/// Fills a section with a record and records its references.
fn set_record(object: &mut ObjectBuilder, section: SectionId, record: &Record) -> Result<(), ObjectError> {
    record.apply(object, section)?;
    object.set_data(section, &record.bytes)
}

/// Adds the start-up code, the header and its tables, the modules' data and
/// resources, and for a library its exports.
pub fn place_program(
    object: &mut ObjectBuilder,
    input: &ProgramInput,
) -> Result<ProgramSections, ProgramError> {
    let entry = add_section(object, section_flags::ENTRY);
    let object_section = add_section(object, section_flags::DATA);
    let component_section = add_section(object, section_flags::DATA);
    let header = add_section(object, section_flags::DATA);
    let registration = add_section(object, section_flags::REGISTRATION);

    let mut icon_ids = IconIds::default();
    let (stubs, start) = if is_in_process(input.kind) {
        let stubs = add_section(object, section_flags::LIBRARY_STUBS);
        let mut dword =
            || Anchor { section: SectionId::UNINITIALIZED, offset: object.reserve_uninitialized(4) };
        let state = LibraryState { first: dword(), second: dword() };
        let code = library_stubs(header, state);
        set_record(object, stubs, &code.code)?;
        for (name, offset) in code.exports {
            object.export(name.as_bytes(), Anchor { section: stubs, offset })?;
        }
        (Some(stubs), library_entry(state))
    } else {
        add_icon(object, &input.icon, &mut icon_ids)?;
        (None, executable_entry(header))
    };
    set_record(object, entry, &start)?;
    object.set_entry(Anchor { section: entry, offset: 0 });

    let (components, component_count) = component_table(&input.components, input.remove_unused_control_info);
    object.set_data(component_section, &components)?;

    let mut modules = Vec::with_capacity(input.modules.len());
    for module in &input.modules {
        match &module.kind {
            ModuleKind::UserControl(UserControl { public: Some(picture), .. }) => {
                add_resource(object, BITMAP_RESOURCE, picture.id, &picture.bitmap)?;
            }
            ModuleKind::UserDocument { icon, .. } => add_icon(object, icon, &mut icon_ids)?,
            _ => {}
        }
        let flags =
            if module.startup { section_flags::STARTUP_MODULE_DATA } else { section_flags::MODULE_DATA };
        let section = add_section(object, flags);
        object.set_data(section, &module.data())?;
        modules.push(section);
    }
    let records: Vec<_> = input.modules.iter().zip(modules.iter().copied()).collect();
    let table = object_table(&records);
    object.set_data(object_section, &table.bytes)?;
    table.apply(object, object_section)?;

    let record = encode_header(&Header {
        kind: input.kind,
        settings: &input.settings,
        require_license_key: input.require_license_key,
        language: &input.language,
        names: &input.names,
        sub_main: input.sub_main.as_deref(),
        used_builtin_controls: input.used_builtin_controls,
        dispatch_slots: input.dispatch_slots,
        module_count: input.modules.len() as u16,
        component_count,
        tables: Tables {
            objects: object_section,
            components: component_section,
            registration,
            project_info: input.project_info,
        },
    });
    set_record(object, header, &record)?;
    object.set_data(registration, &input.registration)?;

    Ok(ProgramSections {
        entry,
        object_table: object_section,
        component_table: component_section,
        header,
        registration,
        stubs,
        modules,
    })
}
