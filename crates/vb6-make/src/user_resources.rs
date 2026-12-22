//! The resources of the project's compiled resource file.

use vb6_formats::res::{ResourceEntry, ResourceId, ResourceType};

/// Why a resource file cannot be used.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ResourceFileError {
    /// The file has no content to read.
    Empty,
    /// The file is not a 32-bit resource file, or a record in it is damaged.
    InvalidFormat,
}

/// Every resource file begins with an empty record.
const SIGNATURE: [u8; 8] = [0, 0, 0, 0, 0x20, 0, 0, 0];

use ResourceFileError::InvalidFormat;

fn word(data: &[u8], at: usize) -> Result<u16, ResourceFileError> {
    let bytes = data.get(at..at + 2).ok_or(InvalidFormat)?;
    Ok(u16::from_le_bytes([bytes[0], bytes[1]]))
}

fn dword(data: &[u8], at: usize) -> Result<u32, ResourceFileError> {
    Ok(u32::from(word(data, at)?) | u32::from(word(data, at + 2)?) << 16)
}

/// Whether the system code page (Windows-1252) has the character.
fn in_code_page(c: char) -> bool {
    matches!(c, '\0'..='\u{7f}' | '\u{81}' | '\u{8d}' | '\u{8f}' | '\u{90}' | '\u{9d}' | '\u{a0}'..='\u{ff}')
        || "€‚ƒ„…†‡ˆ‰Š‹ŒŽ‘’“”•–—˜™š›œžŸ".contains(c)
}

/// A number after `0xFFFF`, or a terminated name.
fn identifier(data: &[u8], at: &mut usize) -> Result<ResourceId, ResourceFileError> {
    if word(data, *at)? == 0xffff {
        let number = word(data, *at + 2)?;
        *at += 4;
        return Ok(ResourceId::Id(number));
    }
    let mut units = Vec::new();
    loop {
        let unit = word(data, *at)?;
        *at += 2;
        if unit == 0 {
            break;
        }
        units.push(unit);
    }
    let name: String = char::decode_utf16(units)
        .map(|c| c.ok().filter(|&c| in_code_page(c)))
        .collect::<Option<_>>()
        .unwrap_or_else(|| unimplemented!("resource name with characters outside the system code page"));
    Ok(ResourceId::Name(name))
}

/// The resources of a resource file, in file order.
pub fn user_resources(data: &[u8]) -> Result<Vec<ResourceEntry>, ResourceFileError> {
    if data.is_empty() {
        return Err(ResourceFileError::Empty);
    }
    if !data.starts_with(&SIGNATURE) {
        return Err(InvalidFormat);
    }
    let mut resources = Vec::new();
    let mut start = 0usize;
    while start < data.len() {
        if start + 8 >= data.len() {
            return Err(InvalidFormat);
        }
        let data_size = dword(data, start)? as usize;
        let header_size = dword(data, start + 4)? as usize;
        if header_size < 0x20 {
            return Err(InvalidFormat);
        }
        let mut at = start + 8;
        let kind = identifier(data, &mut at)?;
        let name = identifier(data, &mut at)?;
        at = (at + 3) & !3;
        let body = at + 16;
        let fits = body <= data.len() && data_size <= data.len() - body;
        if !fits || body != start.saturating_add(header_size) || dword(data, at)? != 0 {
            return Err(InvalidFormat);
        }
        let language = word(data, at + 6)?;
        // A record numbered zero in both type and name holds nothing.
        if kind != ResourceId::Id(0) || name != ResourceId::Id(0) {
            let kind = match kind {
                ResourceId::Id(number) => ResourceType::from_id(number),
                ResourceId::Name(text) => ResourceType::Named(text),
            };
            resources.push(ResourceEntry::new(kind, name, language, data[body..body + data_size].to_vec()));
        }
        start += (header_size + data_size + 3) & !3;
    }
    Ok(resources)
}
