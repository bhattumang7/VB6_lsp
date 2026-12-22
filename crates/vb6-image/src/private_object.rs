//! The private object record of a module and the member descriptions it points at.

use std::collections::BTreeMap;

use vb6_object::{Anchor, SectionId};

use crate::encode::{at, ADDRESS};
use crate::{elements, Arenas, Body, Emitter, ImageError, ImageSink, Ref};

/// The description of a public variable: two pointers, a flags byte at 0x10 and one type element
/// at 0x18. With flag 1 a 16-byte default value follows at the next multiple of 8, and the word
/// at 0x14 points at it.
#[derive(Debug)]
pub struct Variable {
    pub data: Vec<u8>,
    pub link_00: Option<Ref>,
    pub link_04: Option<Ref>,
    pub element_links: BTreeMap<u32, Ref>,
    /// The string of a string default value.
    pub text: Option<Ref>,
}

/// The description of a method or event: the parameter count in bits 2 to 7 of the first byte,
/// and one type element more than that from offset 0x20.
#[derive(Debug)]
pub struct Method {
    pub data: Vec<u8>,
    /// Offset 0x08: constant data placed in a section of its own, in chunks. Its length word
    /// counts every chunk; the bytes stop at the first empty one.
    pub constants: Option<Vec<Vec<u8>>>,
    /// Offset 0x10: one pointer per parameter.
    pub parameters: Vec<Option<Ref>>,
    pub link_14: Option<Ref>,
    pub link_18: Option<Ref>,
    pub element_links: BTreeMap<u32, Ref>,
}

/// The 0x40-byte private object record.
#[derive(Debug)]
pub struct PrivateObject {
    pub data: Vec<u8>,
    /// Offset 0x04: the object's [`crate::ObjectInfo`].
    pub info: Ref,
    pub link_2c: Option<Ref>,
    /// Offset 0x20, counted by the word at 0x10.
    pub variables: Vec<Option<Variable>>,
    /// Offset 0x18, as many as the object's method count.
    pub methods: Vec<Option<Method>>,
    /// Offset 0x24, counted by the word at 0x12.
    pub events: Vec<Option<Method>>,
    /// Offset 0x28, counted by the word at 0x14.
    pub links_28: Vec<Option<Ref>>,
}

impl PrivateObject {
    pub(crate) const LEN: usize = 0x40;
}

const DEFAULT_VALUE: u32 = 1;
const STRING_VALUE: u16 = 8;

fn count(data: &[u8], field: usize) -> usize {
    usize::from(u16::from_le_bytes([data[field], data[field + 1]]))
}

impl Emitter {
    /// A pointer array of `items`, each emitted into a section of its own.
    fn descriptions<T>(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        from: Anchor,
        items: &[Option<T>],
        emit: fn(&Self, &mut dyn ImageSink, &Arenas, &T) -> Result<SectionId, ImageError>,
    ) -> Result<(), ImageError> {
        let array = sink.add_section(1);
        sink.set_data(array, &vec![0; 4 * items.len()])?;
        for (i, item) in (0u32..).zip(items) {
            if let Some(item) = item {
                let section = emit(self, sink, arenas, item)?;
                sink.add_fixup(at(array, 4 * i), at(section, 0), ADDRESS)?;
            }
        }
        sink.add_fixup(from, at(array, 0), ADDRESS)?;
        Ok(())
    }

    fn emit_variable(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        variable: &Variable,
    ) -> Result<SectionId, ImageError> {
        const TOO_SHORT: ImageError = ImageError::Record("record data is too short for its type");
        let data = &variable.data;
        let section = sink.add_section(1);
        let (element, mut end) = elements::walk(data, 0x18, 1)?;
        self.link_elements(sink, arenas, section, 0, &element, &variable.element_links)?;
        let default = (u32::from(data[0x10]) & DEFAULT_VALUE != 0).then(|| (end + 7) & !7);
        if let Some(value) = default {
            end = value + 0x10;
        }
        sink.set_data(section, data.get(..end).ok_or(TOO_SHORT)?)?;
        self.link(sink, arenas, at(section, 0), variable.link_00)?;
        self.link(sink, arenas, at(section, 4), variable.link_04)?;
        if let Some(value) = default {
            sink.add_fixup(at(section, 0x14), at(section, value as u32), ADDRESS)?;
            if count(data, value) == usize::from(STRING_VALUE) {
                self.link(sink, arenas, at(section, value as u32 + 8), variable.text)?;
            }
        }
        Ok(section)
    }

    fn emit_method(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        method: &Method,
    ) -> Result<SectionId, ImageError> {
        let data = &method.data;
        let first = *data.first().ok_or(ImageError::Record("record data is too short for its type"))?;
        let parameters = usize::from(first >> 2);
        if method.parameters.len() != parameters {
            return Err(ImageError::Record("parameter count and pointer array differ"));
        }
        let section = sink.add_section(1);
        let (list, end) = elements::walk(data, 0x20, parameters + 1)?;
        self.link_elements(sink, arenas, section, 0, &list, &method.element_links)?;
        sink.set_data(section, &data[..end])?;
        if let Some(chunks) = &method.constants {
            let blob = sink.add_section(1);
            let total: usize = chunks.iter().map(Vec::len).sum();
            let mut bytes = (total as u32).to_le_bytes().to_vec();
            bytes.extend_from_slice(&[0; 4]);
            chunks.iter().take_while(|chunk| !chunk.is_empty()).for_each(|chunk| bytes.extend_from_slice(chunk));
            sink.set_data(blob, &bytes)?;
            sink.add_fixup(at(blob, 4), at(blob, 8), ADDRESS)?;
            sink.add_fixup(at(section, 8), at(blob, 0), ADDRESS)?;
        }
        self.link_array(sink, arenas, at(section, 0x10), &method.parameters)?;
        self.link(sink, arenas, at(section, 0x14), method.link_14)?;
        self.link(sink, arenas, at(section, 0x18), method.link_18)?;
        Ok(section)
    }

    pub(crate) fn emit_private_object(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        object: &PrivateObject,
        section: SectionId,
        out: &mut Vec<u8>,
    ) -> Result<(), ImageError> {
        let data = &object.data;
        if data.len() != PrivateObject::LEN {
            return Err(ImageError::Record("a private object record is 0x40 bytes"));
        }
        let methods = match &arenas.record(object.info)?.body {
            Body::ObjectInfo(info) => info.descriptor(arenas)?.method_count & 0xFFFF,
            _ => return Err(ImageError::Record("a private object must point at its object information")),
        };
        if object.variables.len() != count(data, 0x10)
            || object.methods.len() != methods as usize
            || object.events.len() != count(data, 0x12)
            || object.links_28.len() != count(data, 0x14)
        {
            return Err(ImageError::Record("private object counts and arrays differ"));
        }
        let off = out.len() as u32;
        out.extend_from_slice(data);
        self.link(sink, arenas, at(section, off + 4), Some(object.info))?;
        self.link(sink, arenas, at(section, off + 0x2C), object.link_2c)?;
        self.descriptions(sink, arenas, at(section, off + 0x20), &object.variables, Self::emit_variable)?;
        self.descriptions(sink, arenas, at(section, off + 0x18), &object.methods, Self::emit_method)?;
        self.descriptions(sink, arenas, at(section, off + 0x24), &object.events, Self::emit_method)?;
        self.link_array(sink, arenas, at(section, off + 0x28), &object.links_28)?;
        out[off as usize..off as usize + 4].fill(0);
        Ok(())
    }
}
