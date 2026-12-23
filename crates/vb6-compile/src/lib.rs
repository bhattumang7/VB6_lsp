//! Compiles the bound modules of a project into the tables of its program image.

mod class_layout;
mod class_method;
mod class_procedures;
mod class_attributes;
mod class_declarations;
mod class_object;
mod compile;
mod constants;
mod declare;
mod event_source;
mod form_source;
mod libraries;
mod literals;
mod member_type;
mod local_order;
mod module_data;
mod names;
mod object_info;
mod optional_default;
mod procedure;
mod project_tables;
mod public_variable;
mod scope;
mod stubs;
mod variable;

pub use class_declarations::{
    class_enum_types, class_member_declarations, class_variable_declarations,
};
pub use class_layout::{instance_layout, InstanceLayout};
pub use class_method::{
    method_description, method_places, method_stub, sink_entry, table_entry, ClassEvent, ClassProcedure,
    MethodParameter, MethodPlace, ParameterShape,
};
pub use class_object::{ClassFacts, ClassIdentity, ClassModule};
pub use compile::{
    attribute_flag, attribute_number, compile_project, compile_project_with_classes, CompileError, ModuleSource,
    ProjectSource, Unsupported,
};
pub use constants::{ConstantEntry, ConstantTable};
pub use event_source::event_source;
pub use form_source::{form_event_source, FORM_EVENTS};
pub use optional_default::default_constants;
pub use libraries::ReferencedLibrary;
pub use literals::StringLiterals;
pub use local_order::order_locals;
pub use module_data::ModuleDataRecords;
pub use names::NameRecords;
pub use object_info::StandardModule;
pub use procedure::{
    ArrayType, LineNumber, Procedure, ProcedureError, RecordType, Slot, SlotKind, EMPTY_FRAME_LOW,
    NO_PARAMETERS_END,
};
pub use project_tables::{
    class_descriptor_flags, form_descriptor_flags, ModuleEntry, ModuleOption, ModuleStatics,
    ProjectFacts, ProjectTables,
};
pub use public_variable::{public_type, ClassTarget, Creation, PublicMember, PublicType};
pub use stubs::{is_startup_procedure, procedure_stub, ProcedureKind};
