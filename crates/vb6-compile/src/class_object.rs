//! The records of a class module.
//!
//! Such a class has one coclass identifier, one interface identifier, no source interface and
//! one event source: the class itself, with its two events `Initialize` and `Terminate`.

use vb6_image::{
    Arenas, Body, BssSymbol, Control, Method, OptionalInfo, PrivateObject, Record, Ref, Variable,
};

use crate::{InstanceLayout, ModuleDataRecords, NameRecords};

/// The length of the object information record with its optional part.
const LEN: usize = 0x78;
/// Where the constant table of a class starts in its object information record.
pub(crate) const CONSTANT_TABLE: u32 = LEN as u32;
/// The event source is a plain interface, not one derived from `IDispatch`.
const SOURCE_FLAGS: u16 = 0x40;
const SOURCE_EVENTS: usize = 2;
/// Where the handlers of `Initialize` and `Terminate` are in the events interface.
const INITIALIZE_OFFSET: u16 = 0x0C;
const TERMINATE_OFFSET: u16 = 0x10;
const NONE: u32 = u32::MAX;
/// The identifier every class module has as its coclass.
const COCLASS: [u8; 16] = [
    0x2A, 0x3D, 0xFB, 0xFC, 0xFA, 0xA0, 0x68, 0x10, 0xA7, 0x38, 0x08, 0x00, 0x2B, 0x33, 0x71, 0xB5,
];
/// The identifier of the events interface of every class module.
const EVENTS: [u8; 16] = [
    0x21, 0x3D, 0xFB, 0xFC, 0xFA, 0xA0, 0x68, 0x10, 0xA7, 0x38, 0x08, 0x00, 0x2B, 0x33, 0x71, 0xB5,
];
const SOURCE_NAME: &[u8] = b"Class";
/// The uninitialised storage of a class module.
pub(crate) const CLASS_STORAGE: u32 = 0x14;
/// Where in that storage the part named after the object's project data starts.
const DATA_SYMBOL_OFFSET: u32 = 8;

/// What differs between two builds of the same class.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ClassIdentity {
    /// The identifier made for this build that offset 0x3C of the object information leads to.
    pub build_id: [u8; 16],
    /// The identifier of the class's default interface, made for this build.
    pub interface_id: [u8; 16],
}

/// The class module at position `module` of the project.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ClassModule {
    pub module: usize,
    pub identity: ClassIdentity,
}

/// The records and values the object information of a class is made of.
#[derive(Debug, Clone)]
pub struct ClassFacts {
    /// The record holding the identifier that offset 0x3C leads to.
    pub link: Ref,
    /// The record holding the coclass identifier.
    pub coclass: Ref,
    /// The record holding the identifier of the default interface.
    pub interface: Ref,
    /// The record holding the identifier of the class's events interface.
    pub events: Ref,
    /// The record holding the name of the event source.
    pub source_name: Ref,
    /// The module's name.
    pub module_name: Vec<u8>,
    /// Where the module's uninitialised storage starts.
    pub storage: u32,
}

impl ClassFacts {
    /// Makes, in the project's order of first use, the records a class refers to.
    pub(crate) fn intern(
        arenas: &mut Arenas,
        data: &mut ModuleDataRecords,
        names: &mut NameRecords,
        identity: &ClassIdentity,
        module_name: &[u8],
        storage: u32,
    ) -> Self {
        let coclass = data.guid(arenas, COCLASS);
        let link = data.guid(arenas, identity.build_id);
        let interface = data.guid(arenas, identity.interface_id);
        let events = data.guid(arenas, EVENTS);
        let source_name = names.intern(arenas, SOURCE_NAME);
        ClassFacts {
            link,
            coclass,
            interface,
            events,
            source_name,
            module_name: module_name.to_vec(),
            storage,
        }
    }

    /// The object information of the class, from the record a module without the optional part
    /// would have. `entries` and `handlers` are those of [`ClassFacts::optional_info`].
    pub(crate) fn object_info(
        &self,
        mut record: Record,
        private_object: Ref,
        entries: Vec<Option<Ref>>,
        handlers: [Option<Ref>; 2],
    ) -> Record {
        let Body::ObjectInfo(info) = &mut record.body else {
            unreachable!("an object information record");
        };
        info.data.resize(LEN, 0);
        info.optional = Some(self.optional_info(&mut info.data, entries, handlers));
        info.private_object = Some(private_object);
        record
    }

    /// The private object of the class, whose object information is at `info`. `creatable` is
    /// what the class's `VB_Creatable` attribute says, false without one. `instance` is the
    /// layout of its module variables, and `variables` has one item for each of them in
    /// declaration order, with the description of those that are `Public`. `methods` has one
    /// item for each procedure in declaration order, with the description of those that are
    /// `Public`.
    pub fn private_object(
        info: Ref,
        creatable: bool,
        instance: &InstanceLayout,
        variables: Vec<Option<Variable>>,
        methods: Vec<Option<Method>>,
    ) -> PrivateObject {
        let mut data = vec![0; 0x40];
        data[0x08..0x0C].copy_from_slice(&NONE.to_le_bytes());
        // The variables fit in an instance, so their number fits.
        data[0x10..0x12].copy_from_slice(&(variables.len() as u16).to_le_bytes());
        data[0x38..0x3C].copy_from_slice(&u32::from(instance.size).to_le_bytes());
        data[0x3C] = instance.alignment;
        data[0x3D] = u8::from(creatable);
        PrivateObject {
            data,
            info,
            link_2c: None,
            variables,
            methods,
            events: Vec::new(),
            links_28: Vec::new(),
        }
    }
    /// Fills offsets 0x38 to 0x78 of `data` and returns what that part points at. `entries`
    /// are the functions of the class's own function table, after those every object has, and
    /// `handlers` are the procedures that handle `Initialize` and `Terminate`.
    ///
    /// # Panics
    ///
    /// If `data` is not the 0x78 bytes of a record with the optional part.
    pub fn optional_info(
        &self,
        data: &mut [u8],
        entries: Vec<Option<Ref>>,
        handlers: [Option<Ref>; 2],
    ) -> OptionalInfo {
        assert_eq!(data.len(), LEN, "the record has its optional part");
        data[0x38..].fill(0);
        for (at, value) in [
            (0x38, 1),
            (0x48, 1),
            (0x58, 1),
            // An instance's size is limited, so the entries of its variables can be counted.
            (0x60, entries.len() as u16),
            (0x64, INITIALIZE_OFFSET),
            (0x66, TERMINATE_OFFSET),
        ] {
            data[at..at + 2].copy_from_slice(&value.to_le_bytes());
        }
        OptionalInfo {
            link_3c: Some(self.link),
            list_44: vec![Some(self.coclass)],
            interfaces: vec![Some(self.interface)],
            source_interfaces: Vec::new(),
            resource_name: self.module_name.clone(),
            controls: vec![self.event_source(handlers)],
            event_links: entries,
            // Neither storage has a name of its own.
            event_link_name: None,
            data_symbol: BssSymbol { offset: self.storage + DATA_SYMBOL_OFFSET, name: None },
        }
    }

    fn event_source(&self, handlers: [Option<Ref>; 2]) -> Control {
        let mut data = [0; 0x28];
        data[0x00..0x02].copy_from_slice(&SOURCE_FLAGS.to_le_bytes());
        data[0x02..0x04].copy_from_slice(&(SOURCE_EVENTS as u16).to_le_bytes());
        for (at, value) in [
            (0x04, NONE),
            (0x0C, NONE),
            (0x24, NONE),
        ] {
            data[at..at + 4].copy_from_slice(&value.to_le_bytes());
        }
        Control {
            data,
            guid: Some(self.events),
            table: Vec::new(),
            name: Some(self.source_name),
            events: handlers.to_vec(),
        }
    }
}
