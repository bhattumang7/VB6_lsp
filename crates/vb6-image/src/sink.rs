use vb6_object::{Anchor, ObjectBuilder, ObjectError, ResourceId, SectionFlags, SectionId};

/// What producing the image asks of the object file.
pub trait ImageSink {
    fn add_section(&mut self, flags: u32) -> SectionId;
    fn set_data(&mut self, section: SectionId, data: &[u8]) -> Result<(), ObjectError>;
    fn add_fixup(&mut self, at: Anchor, target: Anchor, flags: u32) -> Result<(), ObjectError>;
    fn add_import_fixup(&mut self, at: Anchor, dll: Option<&[u8]>, name: &[u8], flags: u32) -> Result<(), ObjectError>;
    fn add_symbol_fixup(&mut self, at: Anchor, name: &[u8], flags: u32) -> Result<(), ObjectError>;
    fn define_symbol(&mut self, name: &[u8], at: Anchor) -> Result<(), ObjectError>;
    fn define_unique_symbol(&mut self, at: Anchor) -> Result<(), ObjectError>;
    fn define_import_symbol(&mut self, symbol: &[u8], dll: Option<&[u8]>, name: &[u8]) -> Result<(), ObjectError>;
    /// Adds the resource of type `kind`, number 1, language 0.
    fn add_type_resource(&mut self, kind: &[u8], data: &[u8]) -> Result<(), ObjectError>;
    /// Reserves uninitialised storage and returns its offset.
    fn reserve_uninitialized(&mut self, size: u32) -> u32;
}

impl ImageSink for ObjectBuilder {
    fn add_section(&mut self, flags: u32) -> SectionId {
        ObjectBuilder::add_section(self, SectionFlags(flags))
    }

    fn set_data(&mut self, section: SectionId, data: &[u8]) -> Result<(), ObjectError> {
        ObjectBuilder::set_data(self, section, data)
    }

    fn add_fixup(&mut self, at: Anchor, target: Anchor, flags: u32) -> Result<(), ObjectError> {
        ObjectBuilder::add_fixup(self, at, target, flags)
    }

    fn add_import_fixup(&mut self, at: Anchor, dll: Option<&[u8]>, name: &[u8], flags: u32) -> Result<(), ObjectError> {
        ObjectBuilder::add_import_fixup(self, at, dll, name, flags)
    }

    fn add_symbol_fixup(&mut self, at: Anchor, name: &[u8], flags: u32) -> Result<(), ObjectError> {
        ObjectBuilder::add_symbol_fixup(self, at, name, flags)
    }

    fn define_symbol(&mut self, name: &[u8], at: Anchor) -> Result<(), ObjectError> {
        ObjectBuilder::define_symbol(self, name, Some(at))
    }

    fn define_unique_symbol(&mut self, at: Anchor) -> Result<(), ObjectError> {
        ObjectBuilder::define_unique_symbol(self, Some(at)).map(drop)
    }

    fn define_import_symbol(&mut self, symbol: &[u8], dll: Option<&[u8]>, name: &[u8]) -> Result<(), ObjectError> {
        ObjectBuilder::define_import_symbol(self, symbol, dll, name)
    }

    fn add_type_resource(&mut self, kind: &[u8], data: &[u8]) -> Result<(), ObjectError> {
        let section = self.add_resource(
            SectionFlags(0),
            ResourceId::Name(kind),
            ResourceId::Number(1),
            ResourceId::Number(0),
        )?;
        ObjectBuilder::set_data(self, section, data)
    }

    fn reserve_uninitialized(&mut self, size: u32) -> u32 {
        ObjectBuilder::reserve_uninitialized(self, size)
    }
}
