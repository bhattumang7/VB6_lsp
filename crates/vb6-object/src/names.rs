//! Name tables. The order in which a table lists its names decides the order of symbols and
//! import entries in the object file.

use crate::ansi;

const BUCKETS: usize = 117;

/// How a name is stored in the string area that belongs to its table. A name starting with `#`
/// is a number and takes no room.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Record {
    /// NUL-terminated.
    Symbol,
    /// NUL-terminated, padded to an even size.
    Library,
    /// A two byte hint of zero, the NUL-terminated name, padded to an even size.
    HintName,
    /// A two byte character count and the UTF-16 characters.
    ResourceString,
}

impl Record {
    pub(crate) fn len(self, name: &[u8]) -> u32 {
        if is_number(name) {
            return 0;
        }
        let len = name.len() as u32;
        match self {
            Self::Symbol => len + 1,
            Self::Library => (len + 2) & !1,
            Self::HintName => (len + 4) & !1,
            Self::ResourceString => (len + 1) * 2,
        }
    }

    pub(crate) fn bytes(self, name: &[u8]) -> Vec<u8> {
        let mut bytes = Vec::new();
        match self {
            Self::Symbol | Self::Library => bytes.extend_from_slice(name),
            Self::HintName => {
                bytes.extend_from_slice(&[0, 0]);
                bytes.extend_from_slice(name);
            }
            Self::ResourceString => {
                bytes.extend_from_slice(&(name.len() as u16).to_le_bytes());
                for &byte in name {
                    let mut units = [0; 2];
                    for unit in ansi::decode(byte).encode_utf16(&mut units) {
                        bytes.extend_from_slice(&unit.to_le_bytes());
                    }
                }
            }
        }
        bytes.resize(self.len(name) as usize, 0);
        bytes
    }
}

pub(crate) fn is_number(name: &[u8]) -> bool {
    name.first() == Some(&b'#')
}

/// The value of a `#` name: leading white space, a sign and digits, wrapping on overflow.
pub(crate) fn number(name: &[u8]) -> u32 {
    let mut rest = name.get(1..).unwrap_or_default();
    while let [b' ' | 9..=13, tail @ ..] = rest {
        rest = tail;
    }
    let negative = rest.first() == Some(&b'-');
    if let [b'-' | b'+', tail @ ..] = rest {
        rest = tail;
    }
    let value = rest
        .iter()
        .take_while(|b| b.is_ascii_digit())
        .fold(0u32, |value, &digit| value.wrapping_mul(10).wrapping_add(u32::from(digit - b'0')));
    if negative {
        value.wrapping_neg()
    } else {
        value
    }
}

fn hash(name: &[u8]) -> u32 {
    name.iter().fold(0u32, |hash, &byte| hash.rotate_left(5).wrapping_add(u32::from(byte)))
}

fn same_ignoring_case(a: &[u8], b: &[u8]) -> bool {
    let fold = |&byte: &u8| ansi::decode(byte).to_lowercase().next();
    a.len() == b.len() && a.iter().map(fold).eq(b.iter().map(fold))
}

#[derive(Debug)]
struct Entry<T> {
    hash: u32,
    name: Vec<u8>,
    value: T,
}

/// A hash table of names, each carrying a value. Entries are referred to by their index.
#[derive(Debug)]
pub(crate) struct NameTable<T> {
    entries: Vec<Entry<T>>,
    /// Indices of the entries of each bucket, oldest first.
    buckets: Vec<Vec<usize>>,
}

impl<T> Default for NameTable<T> {
    fn default() -> Self {
        Self { entries: Vec::new(), buckets: vec![Vec::new(); BUCKETS] }
    }
}

impl<T: Default> NameTable<T> {
    /// A name matches when its hash is equal and it differs at most in case.
    pub(crate) fn find(&self, name: &[u8]) -> Option<usize> {
        let hash = hash(name);
        self.buckets[hash as usize % BUCKETS]
            .iter()
            .rev()
            .copied()
            .find(|&i| self.entries[i].hash == hash && same_ignoring_case(&self.entries[i].name, name))
    }

    pub(crate) fn intern(&mut self, name: &[u8]) -> usize {
        if let Some(index) = self.find(name) {
            return index;
        }
        let hash = hash(name);
        let index = self.entries.len();
        self.entries.push(Entry { hash, name: name.to_vec(), value: T::default() });
        self.buckets[hash as usize % BUCKETS].push(index);
        index
    }

    pub(crate) fn len(&self) -> usize {
        self.entries.len()
    }

    pub(crate) fn name(&self, index: usize) -> &[u8] {
        &self.entries[index].name
    }

    pub(crate) fn value(&self, index: usize) -> &T {
        &self.entries[index].value
    }

    pub(crate) fn value_mut(&mut self, index: usize) -> &mut T {
        &mut self.entries[index].value
    }

    /// Bucket by bucket, newest first within a bucket.
    pub(crate) fn order(&self) -> impl Iterator<Item = usize> + '_ {
        self.buckets.iter().flat_map(|bucket| bucket.iter().rev().copied())
    }

    /// The offset of each entry's record (by index) and the size of the string area.
    pub(crate) fn offsets(&self, record: Record) -> (Vec<u32>, u32) {
        let mut offsets = vec![0; self.len()];
        let mut total = 0;
        for index in self.order() {
            offsets[index] = total;
            total += record.len(self.name(index));
        }
        (offsets, total)
    }
}
