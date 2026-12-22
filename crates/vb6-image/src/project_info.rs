//! The project information record.

use vb6_object::SectionId;

use crate::encode::{at, pointer_array, target};
use crate::{Arenas, Body, Emitter, ImageError, ImageSink, Ref, Word};

/// The 0x28-byte project information record.
#[derive(Debug)]
pub struct ProjectInfo {
    /// Offset 0x04: the [`crate::ObjectTable`], whose object count sizes `modules`.
    pub object_table: Ref,
    pub header_08: [u8; 8],
    /// Offset 0x10: the words the module pointer table is made of. Word `i` of the table is
    /// copied; where it is not zero, it receives the pointer found in word `2 * i`.
    pub modules: Vec<Word>,
    pub header_14: [u8; 4],
    /// Offset 0x18.
    pub link_18: Option<Ref>,
    /// Offset 0x1C.
    pub link_1c: Option<Ref>,
    pub header_20: [u8; 8],
}

impl ProjectInfo {
    pub(crate) const LEN: usize = 0x28;

    fn encode(&self) -> Vec<u8> {
        let mut out = vec![0; 8];
        out.extend_from_slice(&self.header_08);
        out.extend_from_slice(&[0; 4]);
        out.extend_from_slice(&self.header_14);
        out.extend_from_slice(&[0; 8]);
        out.extend_from_slice(&self.header_20);
        out
    }
}

impl Emitter {
    pub(crate) fn emit_project_info(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        info: &ProjectInfo,
        section: SectionId,
        out: &mut Vec<u8>,
    ) -> Result<(), ImageError> {
        let off = out.len() as u32;
        let count = match &arenas.record(info.object_table)?.body {
            Body::ObjectTable(table) if info.object_table.offset == 0 => table.objects.len(),
            _ => return Err(ImageError::Record("project information must point at the object table")),
        };
        self.link(sink, arenas, at(section, off + 4), Some(info.object_table))?;
        self.link(sink, arenas, at(section, off + 0x18), info.link_18)?;
        self.link(sink, arenas, at(section, off + 0x1C), info.link_1c)?;
        let word = |i: usize| {
            info.modules.get(i).copied().ok_or(ImageError::Record("module pointer words are missing"))
        };
        let mut bytes = Vec::with_capacity(4 * count);
        let mut links = Vec::new();
        for i in 0..count {
            let copied = word(i)?;
            let value = match copied {
                Word::Value(value) => value,
                Word::Ref(_) => 0,
            };
            bytes.extend_from_slice(&value.to_le_bytes());
            if copied != Word::Value(0) {
                match word(2 * i)? {
                    Word::Ref(to) => links.push((i as u32, target(arenas, to, self.native)?)),
                    Word::Value(0 | u32::MAX) => {}
                    Word::Value(_) => return Err(ImageError::Record("a module word is not a pointer")),
                }
            }
        }
        pointer_array(sink, at(section, off + 0x10), &bytes, &links)?;
        out.extend_from_slice(&info.encode());
        Ok(())
    }
}
