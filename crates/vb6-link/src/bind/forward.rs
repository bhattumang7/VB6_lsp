//! The libraries imported from: their export tables, forwarders, and the table that records
//! which libraries an image is bound to.

use std::collections::HashSet;
use std::rc::Rc;

use super::pe::{self, Pe};
use super::BindError;

/// Room for the names in the table of bound libraries.
const NAME_ROOM: usize = 0x1000;

pub(super) struct Library {
    pub name: String,
    pub pe: Pe,
}

/// The libraries read so far, by name without regard to case.
pub(super) struct Libraries<'a> {
    load: &'a mut dyn FnMut(&[u8]) -> Option<Vec<u8>>,
    read: Vec<(Vec<u8>, Option<Rc<Library>>)>,
}

impl<'a> Libraries<'a> {
    pub fn new(load: &'a mut dyn FnMut(&[u8]) -> Option<Vec<u8>>) -> Self {
        Self {
            load,
            read: Vec::new(),
        }
    }

    /// `None` when there is no such file or it is not accepted as a program.
    pub fn load(&mut self, name: &[u8]) -> Result<Option<Rc<Library>>, BindError> {
        if let Some((_, found)) = self.read.iter().find(|(n, _)| n.eq_ignore_ascii_case(name)) {
            return Ok(found.clone());
        }
        let shown = String::from_utf8_lossy(name).into_owned();
        let library = match (self.load)(name) {
            Some(data) => Pe::open(data, &shown)?.map(|pe| Rc::new(Library { name: shown, pe })),
            None => None,
        };
        self.read.push((name.to_vec(), library.clone()));
        Ok(library)
    }

    /// The address a forwarder such as `NTDLL.RtlAllocateHeap` leads to, or `None` when it is
    /// left to the loader. Each library passed through is noted in `record`.
    pub fn follow(
        &mut self,
        forwarder: &[u8],
        subsystem_version: u16,
        records: &mut Records,
        record: usize,
    ) -> Result<Option<u32>, BindError> {
        // Before version 6, only forwarders into these system libraries are followed.
        const ALWAYS: [&[u8]; 5] = [
            b"ntdll.",
            b"kernel32.",
            b"advapi32.",
            b"msvcrt.",
            b"msvcirt.",
        ];
        let known = ALWAYS.iter().any(|p| {
            forwarder
                .get(..p.len())
                .is_some_and(|start| start.eq_ignore_ascii_case(p))
        });
        if subsystem_version < 6 && !forwarder.is_empty() && !known {
            return Ok(None);
        }
        let mut current = forwarder.to_vec();
        let mut previous: Option<Vec<u8>> = None;
        let mut seen = HashSet::new();
        loop {
            if !seen.insert((previous.clone(), current.clone())) {
                let name = String::from_utf8_lossy(&current);
                return Err(BindError::new(&name, "forwarders that lead in a circle"));
            }
            let Some(dot) = current.iter().position(|&b| b == b'.') else {
                return Ok(None);
            };
            if dot >= 0x104 {
                return Ok(None);
            }
            let mut name = current[..dot].to_vec();
            name.extend_from_slice(b".DLL");
            let Some(library) = self.load(&name)? else {
                return Ok(None);
            };
            let Some(exports) = Exports::of(&library)? else {
                return Ok(None);
            };
            let dll = &library.pe;
            let symbol = &current[dot + 1..];
            let mut index = u16::MAX;
            if let Some(number) = symbol.strip_prefix(b"#") {
                index = leading_number(number).wrapping_sub(exports.ordinal_base);
                if u32::from(index) >= exports.functions {
                    return Ok(None);
                }
            }
            let functions = exports.functions_table(dll);
            if index == u16::MAX {
                let found = match exports.names_table(dll) {
                    Some(names) => exports.search(&library, names, symbol)?,
                    None if exports.names == 0 => None,
                    None => return Err(BindError::new(&library.name, "an unreadable name table")),
                };
                let Some(position) = found else {
                    return Ok(None);
                };
                index = exports.ordinal(&library, u32::from(position))?;
            }
            records.forwarded(record, &name, dll.time_stamp())?;
            let functions = functions
                .filter(|_| u32::from(index) < exports.functions)
                .ok_or_else(|| {
                    BindError::new(&library.name, "a forwarded function outside the table")
                })?;
            let rva = dll.word(functions + 4 * usize::from(index));
            let address = dll.image_base().wrapping_add(rva);
            let start = dll.image_base().wrapping_add(exports.address);
            if address < start || address >= start.wrapping_add(exports.size) {
                return Ok(Some(address));
            }
            let next = dll
                .string_at(rva)
                .ok_or_else(|| BindError::new(&library.name, "an unreadable forwarder"))?
                .to_vec();
            if previous.as_ref() == Some(&next) {
                return Ok(None);
            }
            previous = Some(std::mem::replace(&mut current, next));
        }
    }
}

/// The number at the start of a string, in 16 bits.
fn leading_number(text: &[u8]) -> u16 {
    let mut rest = text
        .iter()
        .copied()
        .skip_while(|b| matches!(b, b' ' | 9..=13))
        .peekable();
    let negative = rest.peek() == Some(&b'-');
    if matches!(rest.peek(), Some(b'-' | b'+')) {
        rest.next();
    }
    let value = rest.take_while(u8::is_ascii_digit).fold(0u16, |n, d| {
        n.wrapping_mul(10).wrapping_add(u16::from(d - b'0'))
    });
    if negative {
        value.wrapping_neg()
    } else {
        value
    }
}

/// The export directory of a library.
pub(super) struct Exports {
    pub address: u32,
    pub size: u32,
    pub ordinal_base: u16,
    pub functions: u32,
    pub names: u32,
    functions_at: u32,
    names_at: u32,
    ordinals_at: u32,
}

impl Exports {
    pub fn of(library: &Library) -> Result<Option<Self>, BindError> {
        let dll = &library.pe;
        let Some((at, _)) = dll.table(pe::EXPORTS, &library.name)? else {
            return Ok(None);
        };
        if at + 40 > dll.data.len() {
            return Err(BindError::new(&library.name, "a truncated export table"));
        }
        let (address, size) = dll.directory(pe::EXPORTS);
        Ok(Some(Self {
            address,
            size,
            ordinal_base: dll.half(at + 16),
            functions: dll.word(at + 20),
            names: dll.word(at + 24),
            functions_at: dll.word(at + 28),
            names_at: dll.word(at + 32),
            ordinals_at: dll.word(at + 36),
        }))
    }

    pub fn functions_table(&self, dll: &Pe) -> Option<usize> {
        dll.bytes_at(self.functions_at, 4 * u64::from(self.functions))
    }

    pub fn names_table(&self, dll: &Pe) -> Option<usize> {
        dll.bytes_at(self.names_at, 4 * u64::from(self.names))
    }

    /// The function index of the name at `position`.
    pub fn ordinal(&self, library: &Library, position: u32) -> Result<u16, BindError> {
        let dll = &library.pe;
        dll.bytes_at(self.ordinals_at, 2 * u64::from(self.names))
            .map(|at| dll.half(at + 2 * position as usize))
            .ok_or_else(|| BindError::new(&library.name, "an unreadable ordinal table"))
    }

    /// The position of a name in the name table, looked for from the start.
    pub fn search(
        &self,
        library: &Library,
        names: usize,
        name: &[u8],
    ) -> Result<Option<u16>, BindError> {
        if self.names > 0x1_0000 {
            return Err(BindError::new(&library.name, "more than 65536 names"));
        }
        let dll = &library.pe;
        Ok((0..self.names)
            .find(|&n| dll.string_at(dll.word(names + 4 * n as usize)) == Some(name))
            .map(|n| n as u16))
    }
}

struct Forwarded {
    time_stamp: u32,
    name: usize,
}

struct Record {
    time_stamp: u32,
    name: usize,
    forwarded: Vec<Forwarded>,
}

/// What the table of bound libraries will say.
#[derive(Default)]
pub(super) struct Records {
    /// The names, each ended by a zero.
    names: Vec<u8>,
    list: Vec<Record>,
}

impl Records {
    fn name_at(&self, at: usize) -> &[u8] {
        self.names[at..]
            .split(|&b| b == 0)
            .next()
            .unwrap_or_default()
    }

    /// Where a name is among the names, adding it when new. Case is not regarded.
    fn intern(&mut self, name: &[u8]) -> Result<usize, BindError> {
        let mut at = 0;
        // An empty name ends the search, and the next new name takes its place.
        while at < self.names.len() && self.names[at] != 0 {
            let existing = self.name_at(at);
            if existing.eq_ignore_ascii_case(name) {
                return Ok(at);
            }
            at += existing.len() + 1;
        }
        if at + name.len() + 1 > NAME_ROOM - 1 {
            let name = String::from_utf8_lossy(name);
            return Err(BindError::new(&name, "too many library names"));
        }
        self.names.truncate(at);
        self.names.extend_from_slice(name);
        self.names.push(0);
        Ok(at)
    }

    /// The record of a library, made with `time_stamp` when it has none.
    pub fn add(&mut self, name: &[u8], time_stamp: u32) -> Result<usize, BindError> {
        let found = self
            .list
            .iter()
            .position(|r| self.name_at(r.name).eq_ignore_ascii_case(name));
        if let Some(found) = found {
            return Ok(found);
        }
        let name = self.intern(name)?;
        self.list.push(Record {
            time_stamp,
            name,
            forwarded: Vec::new(),
        });
        Ok(self.list.len() - 1)
    }

    /// Marks a library as not to be trusted: a function was missing from it.
    pub fn fail(&mut self, record: usize) {
        self.list[record].time_stamp = 0;
    }

    fn forwarded(&mut self, record: usize, name: &[u8], time_stamp: u32) -> Result<(), BindError> {
        let known = self.list[record]
            .forwarded
            .iter()
            .any(|f| self.name_at(f.name).eq_ignore_ascii_case(name));
        if !known {
            let name = self.intern(name)?;
            self.list[record]
                .forwarded
                .push(Forwarded { time_stamp, name });
        }
        Ok(())
    }

    /// The table: an entry per library, each followed by those it forwards to, an empty
    /// entry, and the names. `None` without libraries.
    pub fn table(&self) -> Result<Option<Vec<u8>>, BindError> {
        if self.list.is_empty() {
            return Ok(None);
        }
        let entries: usize = self.list.iter().map(|r| 1 + r.forwarded.len()).sum();
        let names_at = 8 * entries + 8;
        let size = names_at + self.names.len().next_multiple_of(4);
        if size > usize::from(u16::MAX) {
            return Err(BindError::new(super::IMAGE, "too many bound libraries"));
        }
        let mut table = Vec::with_capacity(size);
        let mut entry = |time_stamp: u32, name: usize, count: usize| {
            table.extend_from_slice(&time_stamp.to_le_bytes());
            table.extend_from_slice(&((names_at + name) as u16).to_le_bytes());
            table.extend_from_slice(&(count as u16).to_le_bytes());
        };
        for record in &self.list {
            entry(record.time_stamp, record.name, record.forwarded.len());
            for forwarded in &record.forwarded {
                entry(forwarded.time_stamp, forwarded.name, 0);
            }
        }
        table.resize(names_at, 0);
        table.extend_from_slice(&self.names);
        table.resize(size, 0);
        Ok(Some(table))
    }
}
