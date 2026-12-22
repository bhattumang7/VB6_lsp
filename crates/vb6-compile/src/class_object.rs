//! The optional part of the object information of a class module that declares nothing.
//!
//! Such a class has one coclass identifier, one interface identifier, no source interface and
//! one event source: the class itself, with its two events `Initialize` and `Terminate`.

use vb6_image::{BssSymbol, Control, OptionalInfo, Ref};

/// The length of the object information record with its optional part.
const LEN: usize = 0x78;
/// The event source is a plain interface, not one derived from `IDispatch`.
const SOURCE_FLAGS: u16 = 0x40;
const SOURCE_EVENTS: usize = 2;
/// Where the handlers of `Initialize` and `Terminate` are in the events interface.
const INITIALIZE_OFFSET: u16 = 0x0C;
const TERMINATE_OFFSET: u16 = 0x10;
const NONE: u32 = u32::MAX;

/// What differs between classes, and between two builds of the same class.
#[derive(Debug, Clone)]
pub struct ClassFacts {
    /// The record holding the identifier new in this build that offset 0x3C leads to.
    pub link: Ref,
    /// The record holding the coclass identifier.
    pub coclass: Ref,
    /// The record holding the identifier of the default interface, new in this build.
    pub interface: Ref,
    /// The record holding the identifier of the class's events interface.
    pub events: Ref,
    /// The record holding the name of the event source.
    pub source_name: Ref,
    /// The module's name.
    pub module_name: Vec<u8>,
    /// Offset 0x74: a word of the building process that the image keeps and nothing reads.
    pub build_word: u32,
    /// Offset 0x1C of the event source: another such word.
    pub source_build_word: u32,
    /// The name registered for the event link storage.
    pub event_link_name: Option<Vec<u8>>,
    /// The storage named after the object's project data.
    pub data_symbol: BssSymbol,
}

impl ClassFacts {
    /// Fills offsets 0x38 to 0x78 of `data` and returns what that part points at.
    ///
    /// # Panics
    ///
    /// If `data` is not the 0x78 bytes of a record with the optional part.
    pub fn optional_info(&self, data: &mut [u8]) -> OptionalInfo {
        assert_eq!(data.len(), LEN, "the record has its optional part");
        data[0x38..].fill(0);
        for (at, value) in [
            (0x38, 1),
            (0x48, 1),
            (0x58, 1),
            (0x64, INITIALIZE_OFFSET),
            (0x66, TERMINATE_OFFSET),
        ] {
            data[at..at + 2].copy_from_slice(&value.to_le_bytes());
        }
        data[0x74..0x78].copy_from_slice(&self.build_word.to_le_bytes());

        OptionalInfo {
            link_3c: Some(self.link),
            list_44: vec![Some(self.coclass)],
            interfaces: vec![Some(self.interface)],
            source_interfaces: Vec::new(),
            resource_name: self.module_name.clone(),
            controls: vec![self.event_source()],
            event_links: Vec::new(),
            event_link_name: self.event_link_name.clone(),
            data_symbol: self.data_symbol.clone(),
        }
    }

    fn event_source(&self) -> Control {
        let mut data = [0; 0x28];
        data[0x00..0x02].copy_from_slice(&SOURCE_FLAGS.to_le_bytes());
        data[0x02..0x04].copy_from_slice(&(SOURCE_EVENTS as u16).to_le_bytes());
        for (at, value) in [
            (0x04, NONE),
            (0x0C, NONE),
            (0x1C, self.source_build_word),
            (0x24, NONE),
        ] {
            data[at..at + 4].copy_from_slice(&value.to_le_bytes());
        }
        Control {
            data,
            guid: Some(self.events),
            table: Vec::new(),
            name: Some(self.source_name),
            events: vec![None; SOURCE_EVENTS],
        }
    }
}
