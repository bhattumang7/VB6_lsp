//! The table of modules that have a designer: forms, controls, property pages,
//! documents and designers.

use vb6_object::{Anchor, SectionId};

use super::record::{Buffer, Fixup, Record, Reference};

/// A GUID as it is laid out in memory.
pub type Guid = [u8; 16];

pub const OBJECT_RECORD_LENGTH: usize = 0x50;
const OBJECT_DATA_POINTER: u32 = 0x48;

/// The picture a public user control shows in a toolbox.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ToolboxBitmap {
    /// The bitmap's resource number.
    pub id: u16,
    /// The bitmap without its file header.
    pub bitmap: Vec<u8>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct UserControl {
    pub class_id: Guid,
    /// The control designer's dword kept at record offset 0x2C.
    pub designer_value: u32,
    /// Present exactly when the control is public.
    pub public: Option<ToolboxBitmap>,
    /// Two settings of the control, kept as record flag bits 15 and 16.
    pub flag_15: bool,
    pub flag_16: bool,
    /// What the control stores behind its form data, from an eight byte
    /// boundary; empty when it stores nothing.
    pub extension: Vec<u8>,
}

/// What a module's kind adds to its record.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ModuleKind {
    Form {
        mdi_child: bool,
    },
    MdiForm,
    UserControl(UserControl),
    PropertyPage {
        class_id: Guid,
    },
    UserDocument {
        class_id: Guid,
        designer_value: u32,
        /// The document's icon, or the product's default one.
        icon: Vec<u8>,
    },
    Designer {
        class_id: Guid,
        mdi_child: bool,
        public: bool,
    },
}

/// One module with a designer.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DesignedModule {
    pub object_id: Guid,
    /// The dword the runtime keeps with the module's instances.
    pub instance_value: u32,
    /// The module byte kept as record flag bits 7..=14.
    pub runtime_byte: u8,
    /// Kept as record flag bit 5.
    pub flag_5: bool,
    /// The program starts with this form.
    pub startup: bool,
    /// The module's form data.
    pub form_data: Vec<u8>,
    pub kind: ModuleKind,
}

impl DesignedModule {
    pub fn flags(&self) -> u32 {
        let common =
            u32::from(self.runtime_byte) << 7 | u32::from(self.startup) << 4 | u32::from(self.flag_5) << 5;
        common
            | match &self.kind {
                ModuleKind::Form { mdi_child } => u32::from(*mdi_child) << 1,
                ModuleKind::MdiForm => 1,
                ModuleKind::UserControl(control) => {
                    3 | u32::from(control.public.is_none()) << 6
                        | u32::from(control.flag_15) << 15
                        | u32::from(control.flag_16) << 16
                }
                ModuleKind::PropertyPage { .. } => 4,
                ModuleKind::UserDocument { .. } => 5,
                ModuleKind::Designer { mdi_child, public, .. } => {
                    6 | u32::from(*mdi_child) | u32::from(*public) << 17
                }
            }
    }

    fn extension(&self) -> &[u8] {
        match &self.kind {
            ModuleKind::UserControl(control) => &control.extension,
            _ => &[],
        }
    }

    /// The content of the module's data section.
    pub fn data(&self) -> Vec<u8> {
        let mut data = Buffer(self.form_data.clone());
        if !self.extension().is_empty() {
            data.align();
            data.put(self.extension());
        }
        data.0
    }

    /// The module's record, without the pointer to its data.
    pub fn record(&self) -> [u8; OBJECT_RECORD_LENGTH] {
        let (value_2c, class_id) = match &self.kind {
            ModuleKind::Form { .. } | ModuleKind::MdiForm => (0, [0; 16]),
            ModuleKind::UserControl(control) => (control.designer_value, control.class_id),
            ModuleKind::PropertyPage { class_id } => (0, *class_id),
            ModuleKind::UserDocument { class_id, designer_value, .. } => (*designer_value, *class_id),
            ModuleKind::Designer { class_id, .. } => (0, *class_id),
        };
        let form_length = self.form_data.len() as u32;
        let extension_length = self.data().len() as u32 - form_length;

        let mut record = Buffer::default();
        record.dword(OBJECT_RECORD_LENGTH as u32);
        record.put(&self.object_id);
        record.put(&[0; 16]);
        record.dword(self.instance_value);
        record.dword(self.flags());
        record.dword(value_2c);
        record.put(&class_id);
        record.dword(form_length);
        record.dword(extension_length);
        record.dword(0);
        record.align();
        record.0.try_into().expect("a fixed layout")
    }
}

/// The object table: a record per module, each pointing at its data section.
pub fn object_table(modules: &[(&DesignedModule, SectionId)]) -> Record {
    let mut table = Record::default();
    for (module, data) in modules {
        let offset = table.bytes.len() as u32 + OBJECT_DATA_POINTER;
        table.bytes.extend_from_slice(&module.record());
        let target = Anchor { section: *data, offset: 0 };
        table.fixups.push(Fixup { offset, to: Reference::Address(target) });
    }
    table
}
