//! Reading of a 32-bit program file as it lies on disk.

use super::BindError;

pub(super) const EXPORTS: usize = 0;
pub(super) const IMPORTS: usize = 1;
pub(super) const SECURITY: usize = 4;
pub(super) const DEBUG: usize = 6;
pub(super) const LOAD_CONFIG: usize = 10;
pub(super) const BOUND_IMPORTS: usize = 11;
pub(super) const RUNTIME_HEADER: usize = 14;

pub(super) const SECTION_HEADER: usize = 40;

pub(super) fn u16_at(data: &[u8], at: usize) -> Option<u16> {
    let bytes = data.get(at..at.checked_add(2)?)?;
    Some(u16::from_le_bytes(bytes.try_into().ok()?))
}

pub(super) fn u32_at(data: &[u8], at: usize) -> Option<u32> {
    let bytes = data.get(at..at.checked_add(4)?)?;
    Some(u32::from_le_bytes(bytes.try_into().ok()?))
}

pub(super) fn set_u16(data: &mut [u8], at: usize, value: u16) {
    data[at..at + 2].copy_from_slice(&value.to_le_bytes());
}

pub(super) fn set_u32(data: &mut [u8], at: usize, value: u32) {
    data[at..at + 4].copy_from_slice(&value.to_le_bytes());
}

#[derive(Clone, Copy)]
pub(super) struct Section {
    pub at: usize,
    pub address: u32,
    pub raw_size: u32,
    pub pointer: u32,
}

/// A file that the system accepts as an image, with its bytes.
pub(super) struct Pe {
    pub data: Vec<u8>,
    /// Offset of the `PE` signature.
    pub nt: usize,
}

impl Pe {
    /// `Ok(None)` for a file that is not accepted as a program.
    pub fn open(data: Vec<u8>, name: &str) -> Result<Option<Self>, BindError> {
        let len = data.len();
        if len < 0x40 {
            return Ok(None);
        }
        let nt = match &data[..2] {
            b"MZ" => {
                let offset = u32_at(&data, 0x3C).unwrap_or(0) as usize;
                if offset < 0x40 || offset > len || len - offset < 0xF8 {
                    return Ok(None);
                }
                offset
            }
            b"PE" => 0,
            _ => return Ok(None),
        };
        if nt + 0xF8 > len || data[nt..nt + 4] != *b"PE\0\0" {
            return Ok(None);
        }
        let pe = Self { data, nt };
        let optional_end = nt + 0x18 + usize::from(pe.half(nt + 0x14));
        if optional_end > len {
            return Ok(None);
        }
        match pe.half(nt + 0x18) {
            0x10B => {}
            0x20B => return Err(BindError::new(name, "a 64-bit image")),
            _ => return Err(BindError::new(name, "an unknown kind of optional header")),
        }
        let directories = u64::from(pe.word(nt + 0x74));
        if nt as u64 + (directories + 0xF) * 8 > len as u64 {
            return Ok(None);
        }
        // Images made by linkers older than version 3 are refused.
        let (major, minor) = (pe.data[nt + 0x1A], pe.data[nt + 0x1B]);
        if major < 3 && minor < 5 {
            return Ok(None);
        }
        let sections = usize::from(pe.half(nt + 6));
        if sections == 0 || optional_end + sections * SECTION_HEADER > len {
            return Ok(None);
        }
        Ok(Some(pe))
    }

    /// A half word of the headers, which `open` has checked to be present.
    pub fn half(&self, at: usize) -> u16 {
        u16_at(&self.data, at).unwrap_or(0)
    }

    /// A word of the headers, which `open` has checked to be present.
    pub fn word(&self, at: usize) -> u32 {
        u32_at(&self.data, at).unwrap_or(0)
    }

    pub fn time_stamp(&self) -> u32 {
        self.word(self.nt + 8)
    }

    pub fn image_base(&self) -> u32 {
        self.word(self.nt + 0x34)
    }

    pub fn file_alignment(&self) -> u32 {
        self.word(self.nt + 0x3C)
    }

    pub fn size_of_headers(&self) -> u32 {
        self.word(self.nt + 0x54)
    }

    pub fn directory_count(&self) -> usize {
        self.word(self.nt + 0x74) as usize
    }

    /// Where the entry of a data directory is in the file.
    pub fn directory_entry(&self, index: usize) -> usize {
        self.nt + 0x78 + 8 * index
    }

    /// Address and size of a data directory; zero when the image has no such entry.
    pub fn directory(&self, index: usize) -> (u32, u32) {
        if index >= self.directory_count() {
            return (0, 0);
        }
        let at = self.directory_entry(index);
        (self.word(at), self.word(at + 4))
    }

    pub fn section_table_end(&self) -> usize {
        self.section_table() + usize::from(self.half(self.nt + 6)) * SECTION_HEADER
    }

    fn section_table(&self) -> usize {
        self.nt + 0x18 + usize::from(self.half(self.nt + 0x14))
    }

    pub fn sections(&self) -> impl Iterator<Item = Section> + '_ {
        let table = self.section_table();
        (0..usize::from(self.half(self.nt + 6))).map(move |n| {
            let at = table + n * SECTION_HEADER;
            Section {
                at,
                address: self.word(at + 12),
                raw_size: self.word(at + 16),
                pointer: self.word(at + 20),
            }
        })
    }

    fn section_of(&self, rva: u32) -> Option<Section> {
        self.sections()
            .find(|s| rva >= s.address && u64::from(rva - s.address) < u64::from(s.raw_size))
    }

    /// The file offset of an address inside a section, and where reading from it must stop.
    fn locate(&self, rva: u32) -> Option<(usize, usize)> {
        let section = self.section_of(rva)?;
        let at = u64::from(section.pointer) + u64::from(rva - section.address);
        if at >= self.data.len() as u64 {
            return None;
        }
        // The limit is taken from the section's address, not from its place in the file.
        let end = u64::from(section.address) + u64::from(section.raw_size);
        Some((at as usize, end.min(self.data.len() as u64) as usize))
    }

    /// The offset of `len` readable bytes at an address inside a section.
    pub fn bytes_at(&self, rva: u32, len: u64) -> Option<usize> {
        let (at, end) = self.locate(rva)?;
        (at as u64 + len <= end as u64).then_some(at)
    }

    /// The zero-terminated string at an address inside a section.
    pub fn string_at(&self, rva: u32) -> Option<&[u8]> {
        let (at, mut end) = self.locate(rva)?;
        if end < at {
            end = self.data.len();
        }
        let len = self.data[at..end].iter().position(|&b| b == 0)?;
        Some(&self.data[at..at + len])
    }

    /// The offset and size of the table a data directory describes, when all of it is in the
    /// file. The headers count as part of the image here.
    pub fn table(&self, index: usize, name: &str) -> Result<Option<(usize, u32)>, BindError> {
        let (rva, size) = self.directory(index);
        if rva == 0 {
            return Ok(None);
        }
        let at = if rva < self.size_of_headers() {
            u64::from(rva)
        } else if let Some(s) = self.section_of(rva) {
            u64::from(s.pointer) + u64::from(rva - s.address)
        } else {
            return Ok(None);
        };
        if at + u64::from(size) >= self.data.len() as u64 {
            return Ok(None);
        }
        if size == 0 {
            return Err(BindError::new(name, "a data directory of size zero"));
        }
        Ok(Some((at as usize, size)))
    }
}
