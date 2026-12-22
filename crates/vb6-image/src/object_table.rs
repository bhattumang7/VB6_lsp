//! The object table of a project and its per-object descriptors.

use vb6_object::SectionId;

use crate::encode::{at, define, uninitialized, ADDRESS};
use crate::{Arenas, Emitter, ImageError, ImageSink, Ref};

pub(crate) const HEADER: usize = 0x54;
pub(crate) const DESCRIPTOR: usize = 0x30;
const NONE: [u8; 4] = [0xFF; 4];
/// Descriptor flag of an object without module level data.
const NO_STORAGE: u32 = 2;

/// The 0x54-byte object table. The fields not listed are pointers or storage the emitter fills in.
#[derive(Debug, Default)]
pub struct ObjectTable {
    /// Offset 0x08.
    pub project_info: Option<Ref>,
    pub header_10: [u8; 4],
    /// Offsets 0x18 to 0x2A.
    pub header_18: [u8; 0x12],
    /// Offsets 0x2C to 0x30.
    pub header_2c: [u8; 4],
    pub header_36: [u8; 2],
    /// Offset 0x40.
    pub project_name: Option<Ref>,
    /// Offsets 0x44 to 0x54.
    pub header_44: [u8; 0x10],
    pub objects: Vec<ObjectDescriptor>,
}

/// A place in uninitialised storage that gets a symbol.
#[derive(Debug, Clone)]
pub struct BssSymbol {
    pub offset: u32,
    pub name: Option<Vec<u8>>,
}

/// The module level data of an object, as offsets in uninitialised storage.
#[derive(Debug, Clone)]
pub struct ObjectStorage {
    pub public: BssSymbol,
    pub statics: Option<u32>,
}

/// One 0x30-byte entry of the object table.
#[derive(Debug, Default)]
pub struct ObjectDescriptor {
    /// Offset 0x00.
    pub info: Option<Ref>,
    /// Offset 0x08.
    pub public_bytes: Option<Ref>,
    /// Offset 0x0C.
    pub static_bytes: Option<Ref>,
    /// Offsets 0x10 and 0x14; present unless flag 2 is set.
    pub storage: Option<ObjectStorage>,
    /// Offset 0x18.
    pub name: Option<Ref>,
    /// Offset 0x1C; the low word counts the method names.
    pub method_count: u32,
    /// Offset 0x20; the list follows the descriptors.
    pub method_names: Option<Vec<Option<Ref>>>,
    pub header_24: u32,
    /// Offset 0x28.
    pub flags: u32,
    pub header_2c: u32,
}

impl ObjectDescriptor {
    fn listed(&self) -> u32 {
        match &self.method_names {
            Some(_) => self.method_count & 0xFFFF,
            None => 0,
        }
    }

    fn check(&self) -> Result<(), ImageError> {
        if self.storage.is_some() == (self.flags & NO_STORAGE != 0) {
            return Err(ImageError::Record("object storage contradicts the descriptor flags"));
        }
        if self.method_names.as_ref().is_some_and(|names| names.len() as u32 != self.listed()) {
            return Err(ImageError::Record("method count and method names differ"));
        }
        Ok(())
    }
}

impl ObjectTable {
    pub(crate) fn entries_end(&self) -> u32 {
        (HEADER + DESCRIPTOR * self.objects.len()) as u32
    }

    /// Where each method name list starts.
    pub(crate) fn list_offsets(&self) -> impl Iterator<Item = u32> + '_ {
        let mut next = self.entries_end();
        self.objects.iter().filter_map(move |object| {
            let start = next;
            next += 4 * object.listed();
            object.method_names.as_ref().map(|_| start)
        })
    }

    pub(crate) fn emitted_len(&self) -> u32 {
        self.entries_end() + 4 * self.objects.iter().map(ObjectDescriptor::listed).sum::<u32>()
    }

    fn encode(&self) -> Result<Vec<u8>, ImageError> {
        let count = u16::try_from(self.objects.len()).map_err(|_| ImageError::Record("too many objects"))?;
        let mut out = Vec::with_capacity(self.emitted_len() as usize);
        out.extend_from_slice(&[0; 8]);
        out.extend_from_slice(&NONE);
        out.extend_from_slice(&NONE);
        out.extend_from_slice(&self.header_10);
        out.extend_from_slice(&[0; 4]);
        out.extend_from_slice(&self.header_18);
        out.extend_from_slice(&count.to_le_bytes());
        out.extend_from_slice(&self.header_2c);
        out.extend_from_slice(&[0; 6]);
        out.extend_from_slice(&self.header_36);
        out.extend_from_slice(&[0; 12]);
        out.extend_from_slice(&self.header_44);
        for object in &self.objects {
            object.check()?;
            out.extend_from_slice(&NONE);
            out.extend_from_slice(&NONE);
            out.extend_from_slice(&[0; 20]);
            out.extend_from_slice(&object.method_count.to_le_bytes());
            out.extend_from_slice(&[0; 4]);
            for value in [object.header_24, object.flags, object.header_2c] {
                out.extend_from_slice(&value.to_le_bytes());
            }
        }
        // The lists hold nothing but pointers.
        out.resize(self.emitted_len() as usize, 0);
        Ok(out)
    }
}

impl Emitter {
    pub(crate) fn emit_object_table(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        table: &ObjectTable,
        section: SectionId,
        out: &mut Vec<u8>,
    ) -> Result<(), ImageError> {
        let off = out.len() as u32;
        let bytes = table.encode()?;
        let scratch = sink.reserve_uninitialized(0x10);
        sink.add_fixup(at(section, off + 0x14), uninitialized(scratch), ADDRESS)?;
        let project = sink.reserve_uninitialized(table.objects.len() as u32 * 0x54 + 0x250);
        sink.add_fixup(at(section, off + 4), uninitialized(project), ADDRESS)?;
        self.link(sink, arenas, at(section, off + 0x40), table.project_name)?;
        self.link(sink, arenas, at(section, off + 8), table.project_info)?;
        sink.add_fixup(at(section, off + 0x30), at(section, off + HEADER as u32), ADDRESS)?;
        let mut list = table.entries_end();
        for (index, object) in table.objects.iter().enumerate() {
            let entry = off + (HEADER + DESCRIPTOR * index) as u32;
            self.link(sink, arenas, at(section, entry), object.info)?;
            self.link(sink, arenas, at(section, entry + 8), object.public_bytes)?;
            self.link(sink, arenas, at(section, entry + 0x0C), object.static_bytes)?;
            if let Some(storage) = &object.storage {
                sink.add_fixup(at(section, entry + 0x10), uninitialized(storage.public.offset), ADDRESS)?;
                define(sink, storage.public.name.as_deref(), uninitialized(storage.public.offset))?;
                if let Some(statics) = storage.statics {
                    sink.add_fixup(at(section, entry + 0x14), uninitialized(statics), ADDRESS)?;
                }
            }
            self.link(sink, arenas, at(section, entry + 0x18), object.name)?;
            if let Some(names) = object.method_names.as_ref().filter(|names| !names.is_empty()) {
                // The list's position is counted from the start of the section.
                sink.add_fixup(at(section, entry + 0x20), at(section, list), ADDRESS)?;
                for (i, name) in (0u32..).zip(names) {
                    self.link(sink, arenas, at(section, list + 4 * i), *name)?;
                }
                list += 4 * object.listed();
            }
        }
        out.extend_from_slice(&bytes);
        Ok(())
    }
}
