//! Sections and where their content comes from.

use std::io::Cursor;
use std::path::PathBuf;

use crate::link::Fixup;
use crate::{ObjectError, SectionId};

/// The flag bit of a resource section.
pub(crate) const RESOURCE: u32 = 2;

/// Content larger than this is kept as a stream.
const LARGEST_BLOCK: usize = 0xFFF0;

#[derive(Debug, Default)]
pub(crate) enum Content {
    #[default]
    Missing,
    /// `data` is already padded as far as `data.len()`, which is the size of the section.
    Memory(Vec<u8>),
    /// The size is that of the stream, rounded up to four bytes.
    Stream(Cursor<Vec<u8>>),
    /// `size` is the size of the file when it was named, rounded up to four bytes.
    File { path: PathBuf, size: u32 },
}

#[derive(Debug, Default)]
pub(crate) struct Section {
    pub(crate) flags: u32,
    content: Content,
    /// Once a section has had content in memory, only new content in memory can replace it.
    was_memory: bool,
    was_file: bool,
    delete_file: bool,
    /// In the order they were added.
    pub(crate) fixups: Vec<Fixup>,
}

pub(crate) fn pad4(value: u32) -> u32 {
    value.wrapping_add(3) & !3
}

impl Section {
    pub(crate) fn new(flags: u32) -> Self {
        let mut section = Self::default();
        section.flags = flags;
        section
    }

    pub(crate) fn is_resource(&self) -> bool {
        self.flags & RESOURCE != 0
    }

    pub(crate) fn set_data(&mut self, data: &[u8]) {
        if data.len() > LARGEST_BLOCK {
            let stream = self.open_stream();
            stream.get_mut().extend_from_slice(data);
            stream.set_position(data.len() as u64);
            return;
        }
        let mut data = data.to_vec();
        if !self.is_resource() {
            data.resize(pad4(data.len() as u32) as usize, 0);
        }
        self.content = Content::Memory(data);
        self.was_memory = true;
    }

    pub(crate) fn open_stream(&mut self) -> &mut Cursor<Vec<u8>> {
        if self.was_memory || self.was_file {
            unimplemented!("replace the memory or file content of a section by a stream");
        }
        self.content = Content::Stream(Cursor::new(Vec::new()));
        match &mut self.content {
            Content::Stream(stream) => stream,
            _ => unreachable!("the content was just made a stream"),
        }
    }

    pub(crate) fn set_file(&mut self, path: PathBuf, delete_after: bool) -> Result<(), ObjectError> {
        if self.was_memory {
            unimplemented!("replace the memory content of a section by a file");
        }
        let length = std::fs::File::open(&path)?.metadata()?.len();
        self.content = Content::File { path, size: pad4(length as u32) };
        self.was_file = true;
        self.delete_file |= delete_after;
        Ok(())
    }

    /// The size the section has in the layout.
    pub(crate) fn size(&self, id: SectionId) -> Result<u32, ObjectError> {
        match &self.content {
            Content::Missing => Err(ObjectError::MissingContent(id)),
            Content::Memory(data) => Ok(data.len() as u32),
            Content::Stream(stream) => Ok(pad4(stream.get_ref().len() as u32)),
            Content::File { size, .. } => Ok(*size),
        }
    }

    /// The bytes written for the section. A file that has grown since it was named is written
    /// whole.
    pub(crate) fn load(&self, id: SectionId) -> Result<Vec<u8>, ObjectError> {
        let size = self.size(id)? as usize;
        let mut data = match &self.content {
            Content::Missing => return Err(ObjectError::MissingContent(id)),
            Content::Memory(data) => data.clone(),
            Content::Stream(stream) => stream.get_ref().clone(),
            Content::File { path, .. } => std::fs::read(path)?,
        };
        if data.len() < size {
            data.resize(size, 0);
        }
        Ok(data)
    }
}

impl Drop for Section {
    fn drop(&mut self) {
        if let Content::File { path, .. } = &self.content {
            if self.delete_file {
                // Removing a temporary file is best effort; there is nobody to tell.
                let _ = std::fs::remove_file(path);
            }
        }
    }
}
