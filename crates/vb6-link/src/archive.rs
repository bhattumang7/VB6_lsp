//! Libraries: the symbol index and the members.

use std::collections::BTreeMap;

use crate::LinkError;

pub(crate) const MAGIC: &[u8] = b"!<arch>\n";
const HEADER: usize = 60;

pub(crate) struct Archive<'a> {
    name: &'a str,
    data: &'a [u8],
    long_names: &'a [u8],
    /// The offset of the member that defines each symbol.
    pub(crate) index: BTreeMap<Vec<u8>, usize>,
}

impl<'a> Archive<'a> {
    fn fail(&self, reason: &'static str) -> LinkError {
        LinkError::Malformed {
            object: self.name.to_string(),
            reason,
        }
    }

    /// The name field and content of the member at `at`.
    fn entry(&self, at: usize) -> Result<(&'a [u8], &'a [u8]), LinkError> {
        let header = at
            .checked_add(HEADER)
            .and_then(|end| self.data.get(at..end))
            .filter(|h| h[58..] == *b"`\n")
            .ok_or_else(|| self.fail("bad member header"))?;
        let size: usize = std::str::from_utf8(&header[48..58])
            .ok()
            .and_then(|s| s.trim_end().parse().ok())
            .ok_or_else(|| self.fail("bad member size"))?;
        let start = at + HEADER;
        let content = start
            .checked_add(size)
            .and_then(|end| self.data.get(start..end))
            .ok_or_else(|| self.fail("truncated member"))?;
        let field = &header[..16];
        let len = field.iter().rposition(|&b| b != b' ').map_or(0, |i| i + 1);
        Ok((&field[..len], content))
    }

    pub(crate) fn open(name: &'a str, data: &'a [u8]) -> Result<Self, LinkError> {
        let mut archive = Archive {
            name,
            data,
            long_names: &[],
            index: BTreeMap::new(),
        };
        let mut at = MAGIC.len();
        let mut linker_members = Vec::new();
        while at < data.len() {
            let (field, content) = archive.entry(at)?;
            match field {
                b"/" => linker_members.push(content),
                b"//" => archive.long_names = content,
                _ => break,
            }
            at += HEADER + content.len() + (content.len() & 1);
        }
        let index = match linker_members[..] {
            [] if at >= data.len() => Some(BTreeMap::new()),
            [] => return Err(archive.fail("no symbol index")),
            [first] => first_index(first),
            [_, second, ..] => second_index(second),
        };
        archive.index = index.ok_or_else(|| archive.fail("bad symbol index"))?;
        Ok(archive)
    }

    /// The name and content of the object at `at`.
    pub(crate) fn member(&self, at: usize) -> Result<(String, &'a [u8]), LinkError> {
        let (field, content) = self.entry(at)?;
        let name = if field.len() > 1 && field[0] == b'/' {
            let offset: usize = std::str::from_utf8(&field[1..])
                .ok()
                .and_then(|s| s.parse().ok())
                .ok_or_else(|| self.fail("bad member name"))?;
            let rest = self
                .long_names
                .get(offset..)
                .ok_or_else(|| self.fail("bad member name"))?;
            rest.iter()
                .copied()
                .take_while(|&b| b != 0 && b != b'\n')
                .collect()
        } else {
            field.to_vec()
        };
        let name = name.strip_suffix(b"/").unwrap_or(&name);
        Ok((String::from_utf8_lossy(name).into_owned(), content))
    }
}

fn word(data: &[u8], at: usize) -> Option<[u8; 4]> {
    data.get(at..at.checked_add(4)?)?.try_into().ok()
}

fn names(data: &[u8]) -> impl Iterator<Item = &[u8]> {
    data.split_inclusive(|&b| b == 0)
        .filter_map(|s| s.strip_suffix(&[0]))
}

/// Big endian: a count, a member offset per symbol, then the names.
fn first_index(data: &[u8]) -> Option<BTreeMap<Vec<u8>, usize>> {
    let count = u32::from_be_bytes(word(data, 0)?) as usize;
    let mut strings = names(data.get(count.checked_mul(4)?.checked_add(4)?..)?);
    let mut index = BTreeMap::new();
    for i in 0..count {
        let offset = u32::from_be_bytes(word(data, 4 + 4 * i)?) as usize;
        index.entry(strings.next()?.to_vec()).or_insert(offset);
    }
    Some(index)
}

/// Little endian: the member offsets, then for each symbol a one based member number.
fn second_index(data: &[u8]) -> Option<BTreeMap<Vec<u8>, usize>> {
    let members = u32::from_le_bytes(word(data, 0)?) as usize;
    let symbols_at = members.checked_mul(4)?.checked_add(4)?;
    let count = u32::from_le_bytes(word(data, symbols_at)?) as usize;
    let numbers = symbols_at + 4;
    let mut strings = names(data.get(count.checked_mul(2)?.checked_add(numbers)?..)?);
    let mut index = BTreeMap::new();
    for i in 0..count {
        let at = numbers + 2 * i;
        let number = usize::from(u16::from_le_bytes(data.get(at..at + 2)?.try_into().ok()?));
        if number == 0 || number > members {
            return None;
        }
        let offset = u32::from_le_bytes(word(data, 4 * number)?) as usize;
        index.entry(strings.next()?.to_vec()).or_insert(offset);
    }
    Some(index)
}
