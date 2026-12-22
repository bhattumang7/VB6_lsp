//! The object information record of a module, with the optional part of objects that have
//! interfaces, controls and events.

use vb6_object::SectionId;

use crate::encode::{at, define, uninitialized, ADDRESS};
use crate::{
    object_table, Arenas, Body, BssSymbol, CopyKind, Declare, Emitter, ImageError, ImageSink,
    ObjectDescriptor, ProcCode, Ref,
};

const HEADER: usize = 0x38;
const OPTIONAL_HEADER: usize = 0x78;
const CONTROL: usize = 0x28;
/// Descriptor flag of an object with the optional part.
const OPTIONAL: u32 = 2;
/// Descriptor flag of an object whose interface identifiers become resources.
const IID_RESOURCES: u32 = 0x800;

/// One entry of the constant table.
#[derive(Debug, Clone, Copy)]
pub enum Constant {
    /// The entry points at a record; what that means depends on the record.
    Record(Ref),
    /// The entry points at this offset of uninitialised storage.
    Storage(u32),
}

/// The 0x38-byte object information record, or 0x78 bytes with its optional part.
#[derive(Debug)]
pub struct ObjectInfo {
    pub data: Vec<u8>,
    /// Offset 0x04.
    pub table: Option<Ref>,
    /// Offset 0x0C.
    pub private_object: Option<Ref>,
    /// Offset 0x18: the object's descriptor in the object table.
    pub object: Ref,
    /// Offset 0x1C: the object's storage.
    pub data_base: u32,
    /// Offset 0x24, counted by the word at 0x20.
    pub methods: Option<Vec<Option<ProcCode>>>,
    /// The table at 0x34, counted by the word at 0x28.
    pub constants: Vec<Constant>,
    pub optional: Option<OptionalInfo>,
}

/// What the optional part at 0x38 points at.
#[derive(Debug)]
pub struct OptionalInfo {
    /// Offset 0x3C.
    pub link_3c: Option<Ref>,
    /// Offset 0x44, counted by the word at 0x38.
    pub list_44: Vec<Option<Ref>>,
    /// Offset 0x54, counted by the word at 0x48: interface identifiers.
    pub interfaces: Vec<Option<Ref>>,
    /// Offset 0x4C, counted by the word at 0x50: source interface identifiers.
    pub source_interfaces: Vec<Option<Ref>>,
    /// The object's name, which names its identifier resources.
    pub resource_name: Vec<u8>,
    /// Offset 0x5C, counted by the word at 0x58.
    pub controls: Vec<Control>,
    /// The pointers ending the event link block of offset 0x6C, counted by the word at 0x60.
    pub event_links: Vec<Option<Ref>>,
    /// The name registered for that block's storage.
    pub event_link_name: Option<Vec<u8>>,
    /// The storage named after the object's project data.
    pub data_symbol: BssSymbol,
}

/// A control or event source: 0x28 bytes, with flags in the first and the event count at 2.
#[derive(Debug)]
pub struct Control {
    pub data: [u8; CONTROL],
    /// Offset 0x08.
    pub guid: Option<Ref>,
    /// Offset 0x14: 8 bytes for each of the word at 0x10, when flag 0x08 or 0x10 is set.
    pub table: Vec<u8>,
    /// Offset 0x20.
    pub name: Option<Ref>,
    /// The handlers after the standard ones of the event sink.
    pub events: Vec<Option<Ref>>,
}

const QUERY_INTERFACE: &[u8] = b"EVENT_SINK_QueryInterface";
const SINK: [&[u8]; 7] = [
    QUERY_INTERFACE,
    b"EVENT_SINK_AddRef",
    b"EVENT_SINK_Release",
    b"Zombie_GetTypeInfoCount",
    b"Zombie_GetTypeInfo",
    b"EVENT_SINK_GetIDsOfNames",
    b"EVENT_SINK_Invoke",
];
const SINK2: [&[u8]; 7] = [
    QUERY_INTERFACE,
    b"EVENT_SINK2_AddRef",
    b"EVENT_SINK2_Release",
    b"Zombie_GetTypeInfoCount",
    b"Zombie_GetTypeInfo",
    b"EVENT_SINK_GetIDsOfNames",
    b"EVENT_SINK_Invoke",
];

fn half(data: &[u8], field: usize) -> usize {
    usize::from(u16::from_le_bytes([data[field], data[field + 1]]))
}

impl Control {
    /// How many imported handlers start the sink.
    fn standard(&self) -> usize {
        if self.data[0] & 8 != 0 {
            7
        } else {
            3
        }
    }

    fn sink_len(&self) -> usize {
        4 * (half(&self.data, 2) + self.standard())
    }

    fn table_len(&self) -> usize {
        if self.data[0] & 0x18 != 0 {
            8 * half(&self.data, 0x10)
        } else {
            0
        }
    }

    fn check(&self) -> Result<(), ImageError> {
        if self.events.len() != half(&self.data, 2) {
            return Err(ImageError::Record("event count and event handlers differ"));
        }
        if self.table.len() != self.table_len() {
            return Err(ImageError::Record("control table and its count differ"));
        }
        Ok(())
    }
}

impl ObjectInfo {
    pub(crate) fn descriptor<'a>(&self, arenas: &'a Arenas) -> Result<&'a ObjectDescriptor, ImageError> {
        const BAD: ImageError = ImageError::Record("object information must point at an object descriptor");
        let Body::ObjectTable(table) = &arenas.record(self.object)?.body else {
            return Err(BAD);
        };
        let entry = (self.object.offset as usize).checked_sub(object_table::HEADER).ok_or(BAD)?;
        if entry % object_table::DESCRIPTOR != 0 {
            return Err(BAD);
        }
        table.objects.get(entry / object_table::DESCRIPTOR).ok_or(BAD)
    }

    fn check_length(&self) -> Result<(), ImageError> {
        let expected = if self.optional.is_some() { OPTIONAL_HEADER } else { HEADER };
        if self.data.len() != expected {
            return Err(ImageError::Record("object information has the wrong length"));
        }
        let methods = self.methods.as_ref().map(Vec::len);
        if self.constants.len() != half(&self.data, 0x28)
            || methods.is_some_and(|len| len != half(&self.data, 0x20))
        {
            return Err(ImageError::Record("object information counts and arrays differ"));
        }
        if let Some(optional) = &self.optional {
            if optional.list_44.len() != half(&self.data, 0x38)
                || optional.interfaces.len() != half(&self.data, 0x48)
                || optional.source_interfaces.len() != half(&self.data, 0x50)
                || optional.controls.len() != half(&self.data, 0x58)
                || optional.event_links.len() != half(&self.data, 0x60)
            {
                return Err(ImageError::Record("object information counts and arrays differ"));
            }
            optional.controls.iter().try_for_each(Control::check)?;
        }
        Ok(())
    }

    /// The bytes the optional part adds after the method table.
    fn optional_len(&self) -> usize {
        self.optional.as_ref().map_or(0, |optional| {
            let controls: usize =
                optional.controls.iter().map(|c| CONTROL + c.table_len() + 0x0C + c.sink_len()).sum();
            4 * (optional.list_44.len()
                + optional.interfaces.len()
                + optional.source_interfaces.len()
                + optional.event_links.len())
                + controls
        })
    }

    /// The length pointers into later records are counted with: the method table is included
    /// even when there is no pointer to it.
    pub(crate) fn counted_len(&self) -> Result<u32, ImageError> {
        self.check_length()?;
        let len = self.data.len()
            + 4 * half(&self.data, 0x20)
            + 4 * self.constants.len()
            + self.optional_len();
        Ok(len as u32)
    }

    /// The part of the record a pointer can lead into: the header and the constant table.
    pub(crate) fn addressed_len(&self) -> u32 {
        (self.data.len() + 4 * self.constants.len()) as u32
    }
}

/// The 16 bytes of an interface identifier held in a plain record.
fn identifier(arenas: &Arenas, to: Option<Ref>) -> Result<[u8; 16], ImageError> {
    const BAD: ImageError = ImageError::Record("an interface identifier must be 16 bytes of a plain record");
    let to = to.ok_or(BAD)?;
    let Body::Copy { data, .. } = &arenas.record(to)?.body else {
        return Err(BAD);
    };
    let start = to.offset as usize;
    data.get(start..start + 16).and_then(|b| b.try_into().ok()).ok_or(BAD)
}

fn put(out: &mut [u8], at: usize, value: u32) {
    out[at..at + 4].copy_from_slice(&value.to_le_bytes());
}

impl Emitter {
    fn constant(
        &mut self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        constant: Constant,
        from: vb6_object::Anchor,
    ) -> Result<(), ImageError> {
        let to = match constant {
            Constant::Storage(offset) => {
                sink.add_fixup(from, uninitialized(offset), ADDRESS)?;
                return Ok(());
            }
            Constant::Record(to) => to,
        };
        let skip = match &arenas.record(to)?.body {
            Body::ProcStub { .. } if self.native => return Ok(()),
            Body::Declare(Declare::Static { dll, function }) => {
                sink.add_import_fixup(from, dll.as_deref(), function, ADDRESS)?;
                return Ok(());
            }
            Body::Type6 { .. } => return self.cache(sink, 6, to, from).map(drop),
            Body::Type21 { .. } => return self.cache(sink, 0x15, to, from).map(drop),
            Body::Copy { kind: CopyKind::Type11 | CopyKind::Type12, .. } => 4,
            Body::Declare(Declare::Dynamic { .. }) => 0x18,
            _ => 0,
        };
        self.link(sink, arenas, from, Some(Ref { offset: to.offset + skip, ..to }))
    }

    pub(crate) fn emit_object_info(
        &mut self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        info: &ObjectInfo,
        here: Ref,
        section: SectionId,
        out: &mut Vec<u8>,
    ) -> Result<(), ImageError> {
        info.check_length()?;
        let descriptor = info.descriptor(arenas)?;
        if info.optional.is_some() != (descriptor.flags & OPTIONAL != 0) {
            return Err(ImageError::Record("the optional part contradicts the descriptor flags"));
        }
        let off = out.len() as u32;
        let header = info.data.len();
        let mut record = info.data.clone();

        self.link(sink, arenas, at(section, off + 4), info.table)?;
        self.link(sink, arenas, at(section, off + 0x0C), info.private_object)?;
        self.link(sink, arenas, at(section, off + 0x18), Some(info.object))?;
        sink.add_fixup(at(section, off + 0x1C), uninitialized(info.data_base), ADDRESS)?;

        sink.add_fixup(at(section, off + 0x34), at(section, off + header as u32), ADDRESS)?;
        for (i, &constant) in (0u32..).zip(&info.constants) {
            self.constant(sink, arenas, constant, at(section, off + header as u32 + 4 * i))?;
        }
        put(&mut record, 0x34, 0);
        record.resize(header + 4 * info.constants.len(), 0);

        if let Some(methods) = info.methods.as_ref().filter(|methods| !methods.is_empty()) {
            let table = off + record.len() as u32;
            sink.add_fixup(at(section, off + 0x24), at(section, table), ADDRESS)?;
            for (i, method) in (0u32..).zip(methods) {
                if let Some(proc) = method {
                    let code = at(proc.section, u32::from(proc.code_len));
                    sink.add_fixup(at(section, table + 4 * i), code, ADDRESS)?;
                }
            }
            record.resize(record.len() + 4 * methods.len(), 0);
        }

        if let Some(optional) = &info.optional {
            self.emit_optional(sink, arenas, info, optional, descriptor.flags, here, section, off, &mut record)?;
        }

        put(&mut record, 0x0C, u32::MAX);
        put(&mut record, 0x04, 0);
        put(&mut record, 0x10, u32::MAX);
        put(&mut record, 0x08, 0);
        put(&mut record, 0x1C, 0);
        out.extend_from_slice(&record);
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    fn emit_optional(
        &mut self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        info: &ObjectInfo,
        optional: &OptionalInfo,
        flags: u32,
        here: Ref,
        section: SectionId,
        off: u32,
        record: &mut Vec<u8>,
    ) -> Result<(), ImageError> {
        self.link(sink, arenas, at(section, off + 0x3C), optional.link_3c)?;

        let start = record.len();
        // Data is placed in the content as if the method table were there; without it the
        // bytes land that much earlier than the pointers to them.
        let gap = match &info.methods {
            Some(_) => 0,
            None => 4 * half(&info.data, 0x20),
        };
        let mut len = start;
        let mut place = |sink: &mut dyn ImageSink, field: u32, size: usize| {
            let place = off + len as u32;
            len += size;
            sink.add_fixup(at(section, off + field), at(section, place), ADDRESS).map(|()| place)
        };
        let list_44 = place(sink, 0x44, 4 * optional.list_44.len())?;
        let interfaces = place(sink, 0x54, 4 * optional.interfaces.len())?;
        let sources = place(sink, 0x4C, 4 * optional.source_interfaces.len())?;
        let controls = place(sink, 0x5C, CONTROL * optional.controls.len())?;
        let event_links = place(sink, 0x68, 0)?;

        let block = half(&info.data, 0x60)
            .wrapping_add(half(&info.data, 0x62))
            .wrapping_add(7)
            & 0xFFFF;
        let cache = sink.reserve_uninitialized(4 * block as u32 + 0x0C);
        sink.add_fixup(at(section, off + 0x6C), uninitialized(cache), ADDRESS)?;
        define(sink, optional.event_link_name.as_deref(), uninitialized(cache + 0x0C))?;

        // Everything after the constant and method tables starts out as zeros.
        record.resize(info.counted_len()? as usize - gap, 0);

        let pointers = [(list_44, &optional.list_44), (interfaces, &optional.interfaces)];
        for (base, items) in pointers {
            for (i, to) in (0u32..).zip(items) {
                self.link(sink, arenas, at(section, base + 4 * i), *to)?;
            }
        }
        self.identifiers(sink, arenas, flags, b"_IID_", &optional.resource_name, &optional.interfaces)?;
        for (i, to) in (0u32..).zip(&optional.source_interfaces) {
            self.link(sink, arenas, at(section, sources + 4 * i), *to)?;
        }
        self.identifiers(sink, arenas, flags, b"_SRCIID_", &optional.resource_name, &optional.source_interfaces)?;

        // Where in the record a section position is written.
        let index = |place: u32| {
            ((place - off) as usize)
                .checked_sub(gap)
                .ok_or(ImageError::Record("a missing method table moves data before the record"))
        };
        for (i, control) in optional.controls.iter().enumerate() {
            let start = index(controls)? + CONTROL * i;
            record[start..start + CONTROL].copy_from_slice(&control.data);
        }
        let mut next = event_links - off + 4 * optional.event_links.len() as u32;
        for (i, control) in (0u32..).zip(&optional.controls) {
            let item = controls + CONTROL as u32 * i;
            self.link(sink, arenas, at(section, item + 8), control.guid)?;
            if !control.table.is_empty() {
                let table = index(off + next)?;
                record[table..table + control.table.len()].copy_from_slice(&control.table);
                sink.add_fixup(at(section, item + 0x14), at(section, off + next), ADDRESS)?;
                next += control.table.len() as u32;
            }
            let events = off + next;
            sink.add_fixup(at(section, item + 0x18), at(section, events), ADDRESS)?;
            self.link(sink, arenas, at(section, item + 0x20), control.name)?;
            sink.add_fixup(at(section, events + 4), at(section, item), ADDRESS)?;
            self.link(sink, arenas, at(section, events + 8), Some(here))?;

            let handlers = events + 0x0C;
            let names = if control.data[0] & 0x10 != 0 { &SINK2 } else { &SINK };
            for (k, name) in (0u32..).zip(&names[..control.standard()]) {
                sink.add_import_fixup(at(section, handlers + 4 * k), None, name, ADDRESS)?;
            }
            for (k, to) in (control.standard() as u32..).zip(&control.events) {
                self.link(sink, arenas, at(section, handlers + 4 * k), *to)?;
            }
            let zeros = index(events)?;
            record[zeros..zeros + 0x0C + control.sink_len()].fill(0);
            next += 0x0C + control.sink_len() as u32;

            let item = index(item)?;
            record[item + 8..item + 0x0C].fill(0);
            record[item + 0x14..item + 0x1C].fill(0);
        }
        for (i, to) in (0u32..).zip(&optional.event_links) {
            self.link(sink, arenas, at(section, event_links + 4 * i), *to)?;
        }
        let data = &optional.data_symbol;
        define(sink, data.name.as_deref(), uninitialized(data.offset))?;
        put(record, 0x44, 0);
        put(record, 0x54, 0);
        put(record, 0x5C, 0);
        Ok(())
    }

    /// Adds the resource listing an object's interface identifiers.
    fn identifiers(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        flags: u32,
        prefix: &[u8],
        name: &[u8],
        items: &[Option<Ref>],
    ) -> Result<(), ImageError> {
        if flags & IID_RESOURCES == 0 || items.is_empty() {
            return Ok(());
        }
        let mut bytes = ((items.len() as u32) << 4).to_le_bytes().to_vec();
        for &item in items {
            bytes.extend_from_slice(&identifier(arenas, item)?);
        }
        sink.add_type_resource(&[prefix, name].concat(), &bytes)?;
        Ok(())
    }
}
