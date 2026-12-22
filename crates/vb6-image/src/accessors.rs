//! The Get, Let and Set stubs of a public variable of a class.

use vb6_object::SectionId;

use crate::encode::{at, ADDRESS};
use crate::{Arenas, Emitter, ImageError, ImageSink, Ref};

/// The stubs of one public variable.
#[derive(Debug)]
pub struct Accessors {
    /// The record's data length.
    pub len: u32,
    /// The variable's offset in the object.
    pub offset: u16,
    /// The variable's type code, its automation type.
    pub type_code: u16,
    /// Stored in the stubs of types that need it.
    pub extra: u16,
    /// The constant table of the object, for types that need it.
    pub constants: Option<Ref>,
}

struct Stub {
    code: &'static [u8],
    /// Where the variable offset goes.
    offset: usize,
    /// Where the runtime routine's address goes.
    routine: u32,
    /// Where the constant table pointer and the extra word go.
    wide: Option<(u32, usize)>,
}

/// `add dword [esp+4], offset; mov ecx, routine; jmp ecx`
const SHORT: Stub = Stub {
    code: &[0x81, 0x44, 0x24, 0x04, 0x11, 0x11, 0, 0, 0xB9, 0x11, 0x11, 0x11, 0x11, 0xFF, 0xE1],
    offset: 4,
    routine: 9,
    wide: None,
};

/// `pop eax; add dword [esp], offset; push extra; push constants; push eax; mov ecx, routine;
/// jmp ecx`
const WIDE: Stub = Stub {
    code: &[
        0x58, 0x81, 0x04, 0x24, 0x11, 0x11, 0, 0, 0x68, 0x11, 0x11, 0, 0, 0x68, 0x11, 0x11, 0x11,
        0x11, 0x50, 0xB9, 0x11, 0x11, 0x11, 0x11, 0xFF, 0xE1,
    ],
    offset: 4,
    routine: 0x14,
    wide: Some((0x0E, 9)),
};

impl Accessors {
    /// The runtime routines, by ordinal, one per stub.
    fn routines(&self) -> Result<&'static [u16], ImageError> {
        Ok(match self.type_code {
            2 | 11 => &[300, 306],
            3 | 4 => &[301, 307],
            5..=7 => &[302, 308],
            8 => &[303, 309],
            9 => &[305, 311, 313],
            10 => &[314, 315, 316],
            12 => &[304, 310, 312],
            17 => &[317, 318],
            _ => return Err(ImageError::Record("no accessors exist for this variable type")),
        })
    }

    fn stub(&self) -> Stub {
        if self.type_code == 10 {
            WIDE
        } else {
            SHORT
        }
    }

    pub(crate) fn emitted_len(&self) -> Result<u32, ImageError> {
        Ok((self.routines()?.len() * self.stub().code.len()) as u32)
    }
}

impl Emitter {
    pub(crate) fn emit_accessors(
        &self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        accessors: &Accessors,
        section: SectionId,
        out: &mut Vec<u8>,
    ) -> Result<(), ImageError> {
        let stub = accessors.stub();
        for &routine in accessors.routines()? {
            let start = out.len();
            let off = start as u32;
            out.extend_from_slice(stub.code);
            let field = start + stub.offset;
            out[field..field + 2].copy_from_slice(&accessors.offset.to_le_bytes());
            let name = format!("#{routine}").into_bytes();
            sink.add_import_fixup(at(section, off + stub.routine), None, &name, ADDRESS)?;
            if let Some((constants, extra)) = stub.wide {
                let to = accessors
                    .constants
                    .ok_or(ImageError::Record("this variable type needs the constant table"))?;
                self.link(sink, arenas, at(section, off + constants), Some(to))?;
                out[start + extra..start + extra + 2].copy_from_slice(&accessors.extra.to_le_bytes());
            }
        }
        Ok(())
    }
}
