//! Icon resources.

use vb6_formats::res::{ResourceEntry, ResourceId, ResourceType};

/// Icon images are numbered from here.
const IMAGE_ID_BASE: u32 = 30000;

/// The icon and icon group numbers a program has used so far.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct IconIds {
    pub groups: u32,
    pub images: u32,
}

/// Why an icon cannot be turned into resources.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum IconError {
    /// The data ends before what it announces.
    Truncated,
    /// Neither a wrapped picture nor an icon directory.
    NotAnIcon,
}

fn read(data: &[u8], at: usize, length: usize) -> Result<&[u8], IconError> {
    at.checked_add(length).and_then(|end| data.get(at..end)).ok_or(IconError::Truncated)
}

fn word(data: &[u8], at: usize) -> Result<u16, IconError> {
    Ok(u16::from_le_bytes(read(data, at, 2)?.try_into().expect("two bytes")))
}

fn dword(data: &[u8], at: usize) -> Result<u32, IconError> {
    Ok(u32::from_le_bytes(read(data, at, 4)?.try_into().expect("four bytes")))
}

/// The resources of one icon: each image in directory order, then the group.
///
/// `data` is the contents of an icon file, possibly behind the eight byte
/// `lt` headers a stored picture carries.
pub fn icon_resources(data: &[u8], ids: &mut IconIds) -> Result<Vec<ResourceEntry>, IconError> {
    let mut start = 0;
    loop {
        match read(data, start, 2)? {
            b"lt" => start += 8,
            [0, 0] => break,
            _ => return Err(IconError::NotAnIcon),
        }
    }
    let header = read(data, start, 6)?;
    let count = u16::from_le_bytes([header[4], header[5]]);
    let mut group = header.to_vec();
    let mut resources = Vec::with_capacity(usize::from(count) + 1);
    for index in 0..usize::from(count) {
        let entry = start + 6 + index * 16;
        ids.images += 1;
        let size = dword(data, entry + 8)?;
        let offset = dword(data, entry + 12)?;
        let image_start = start.checked_add(offset as usize).ok_or(IconError::Truncated)?;
        let image = read(data, image_start, size as usize)?;
        if image.len() < 16 {
            unimplemented!("icon image of {size} bytes: planes and bit count lie past its end");
        }
        // Identifiers are 16 bits wide and wrap.
        let id = IMAGE_ID_BASE.wrapping_add(ids.images) as u16;
        group.extend_from_slice(read(data, entry, 4)?);
        group.extend_from_slice(&word(image, 12)?.to_le_bytes());
        group.extend_from_slice(&word(image, 14)?.to_le_bytes());
        group.extend_from_slice(&size.to_le_bytes());
        group.extend_from_slice(&id.to_le_bytes());
        resources.push(ResourceEntry::new(ResourceType::Icon, ResourceId::Id(id), 0, image.to_vec()));
    }
    ids.groups += 1;
    let id = ResourceId::Id(ids.groups as u16);
    resources.push(ResourceEntry::new(ResourceType::GroupIcon, id, 0, group));
    Ok(resources)
}
