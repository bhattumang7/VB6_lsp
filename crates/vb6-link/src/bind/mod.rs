//! Binding: the addresses of imported functions are written into an image ahead of loading,
//! with the time stamps that tell the loader whether they still hold.

mod forward;
mod header;
mod pe;

use std::fmt;

use pe::{set_u16, set_u32, u32_at, Pe};

/// Name under which the image being bound appears in errors.
const IMAGE: &str = "image";
const DESCRIPTOR: usize = 20;
const NO_BIND: u16 = 0x0800;
/// A runtime header this long, with one of these flags, marks a managed image.
const RUNTIME_HEADER_SIZE: u32 = 0x48;
const MANAGED_FLAGS: u8 = 0x09;

/// Why an image is left exactly as it was.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Unchanged {
    /// The file is not accepted as a program.
    NotAnImage,
    /// Its base address is in the upper half of the address space.
    SystemImage,
    /// Its header asks for it not to be bound.
    BindingRefused,
    /// It carries a signature.
    Signed,
    /// It holds managed code that binding would break.
    ManagedCode,
    /// It imports from the kernel or from a driver.
    KernelImports,
    /// Nothing binding would write differs from what is there, which includes an image that
    /// imports nothing.
    NothingToWrite,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Bound {
    Image(Vec<u8>),
    Unchanged(Unchanged),
}

/// A file whose binding is not defined.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BindError {
    pub file: String,
    pub reason: &'static str,
}

impl BindError {
    fn new(file: &str, reason: &'static str) -> Self {
        Self {
            file: file.to_owned(),
            reason,
        }
    }
}

impl fmt::Display for BindError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{}: cannot bind: {}", self.file, self.reason)
    }
}

impl std::error::Error for BindError {}

/// Binds a linked image. `load` gives the bytes of a DLL from its name, as the name is written
/// in an import table or a forwarder, or `None` when there is no such file.
pub fn bind(
    image: &[u8],
    load: &mut dyn FnMut(&[u8]) -> Option<Vec<u8>>,
) -> Result<Bound, BindError> {
    let unchanged = |why| Ok(Bound::Unchanged(why));
    let Some(pe) = Pe::open(image.to_vec(), IMAGE)? else {
        return unchanged(Unchanged::NotAnImage);
    };
    if pe.image_base() >= 0x8000_0000 {
        return unchanged(Unchanged::SystemImage);
    }
    if pe.half(pe.nt + 0x5E) & NO_BIND != 0 {
        return unchanged(Unchanged::BindingRefused);
    }
    let (at, size) = pe.directory(pe::SECURITY);
    if at != 0 && (size != 0 || (at as usize) < pe.data.len()) {
        return unchanged(Unchanged::Signed);
    }
    if let Some((at, size)) = pe.table(pe::RUNTIME_HEADER, IMAGE)? {
        if size >= RUNTIME_HEADER_SIZE && pe.data[at + 0x10] & MANAGED_FLAGS != 0 {
            return unchanged(Unchanged::ManagedCode);
        }
    }
    let Some((imports, imports_size)) = pe.table(pe::IMPORTS, IMAGE)? else {
        return unchanged(Unchanged::NothingToWrite);
    };
    let descriptors = descriptors(&pe, imports, imports_size)?;
    let kernel = descriptors
        .iter()
        .filter_map(|&at| pe.string_at(pe.word(at + 12)))
        .any(is_kernel_module);
    if kernel {
        return unchanged(Unchanged::KernelImports);
    }

    let mut binder = Binder {
        image: pe,
        libraries: forward::Libraries::new(load),
        records: forward::Records::default(),
        changed: false,
        complete: false,
    };
    for at in descriptors {
        binder.descriptor(at)?;
    }
    binder.finish()
}

/// The offsets of the import descriptors, up to the one without a name.
fn descriptors(pe: &Pe, at: usize, size: u32) -> Result<Vec<usize>, BindError> {
    let mut found = Vec::new();
    for at in (at..at + size as usize).step_by(DESCRIPTOR) {
        if at + DESCRIPTOR > pe.data.len() {
            return Err(BindError::new(IMAGE, "a truncated import table"));
        }
        if pe.word(at + 12) == 0 {
            break;
        }
        found.push(at);
    }
    Ok(found)
}

fn is_kernel_module(name: &[u8]) -> bool {
    // The extension starts at the first dot.
    let driver = name
        .iter()
        .position(|&b| b == b'.')
        .is_some_and(|dot| name[dot..].eq_ignore_ascii_case(b".sys"));
    driver || name.eq_ignore_ascii_case(b"ntoskrnl.exe") || name.eq_ignore_ascii_case(b"hal.dll")
}

/// What one import was found to be.
struct Import {
    /// The address to write, or `None` for a forwarder left to the loader.
    address: Option<u32>,
    /// The position of the name in the export table, when the recorded hint did not find it.
    hint: Option<u16>,
}

struct Binder<'a> {
    image: Pe,
    libraries: forward::Libraries<'a>,
    records: forward::Records,
    changed: bool,
    /// Whether every function of the last library looked at was found. It decides whether
    /// the table of bound libraries is written.
    complete: bool,
}

impl Binder<'_> {
    fn descriptor(&mut self, at: usize) -> Result<(), BindError> {
        let Some(name) = self.image.string_at(self.image.word(at + 12)) else {
            return Ok(());
        };
        let name = name.to_vec();
        let Some(library) = self.libraries.load(&name)? else {
            self.records.add(&name, 0)?;
            return Ok(());
        };
        let Some(exports) = forward::Exports::of(&library)? else {
            return Ok(());
        };
        let lookup = self.image.word(at);
        let Some(first) = self.image.bytes_at(lookup, 4) else {
            return Ok(());
        };
        if self.image.word(first) == 0 {
            return Ok(());
        }
        let record = self.records.add(&name, library.pe.time_stamp())?;

        let mut entries = Vec::new();
        loop {
            let entry = u32_at(&self.image.data, first + 4 * entries.len())
                .ok_or_else(|| BindError::new(IMAGE, "an import list without an end"))?;
            if entry == 0 {
                break;
            }
            entries.push(entry);
        }

        let mut imports = Vec::with_capacity(entries.len());
        for &entry in &entries {
            match self.import(entry, &library, &exports, record)? {
                Some(import) => imports.push(import),
                None => {
                    self.records.fail(record);
                    self.complete = false;
                    return Ok(());
                }
            }
        }

        let Some(addresses) = self.image.bytes_at(self.image.word(at + 16), 4) else {
            self.complete = false;
            return Ok(());
        };
        self.complete = true;
        self.write(at, addresses, &entries, &imports)
    }

    /// Looks one import up; `None` when the library does not have it.
    fn import(
        &mut self,
        entry: u32,
        library: &forward::Library,
        exports: &forward::Exports,
        record: usize,
    ) -> Result<Option<Import>, BindError> {
        let dll = &library.pe;
        let Some(functions) = exports.functions_table(dll) else {
            return Ok(None);
        };
        let mut hint = None;
        let index = if entry & 0x8000_0000 != 0 {
            u32::from((entry as u16).wrapping_sub(exports.ordinal_base))
        } else {
            let Some(by_name) = self.image.bytes_at(entry, 4) else {
                return Ok(None);
            };
            let Some(names) = exports.names_table(dll) else {
                return Ok(None);
            };
            let name = self.image.data[by_name + 2..]
                .split(|&b| b == 0)
                .next()
                .unwrap_or_default()
                .to_vec();
            let recorded = u32::from(self.image.half(by_name));
            // One past the functions, in 16 bits, stands for "not found".
            let mut index = (exports.functions as u16).wrapping_add(1);
            if recorded < exports.names
                && dll.string_at(dll.word(names + 4 * recorded as usize)) == Some(&name[..])
            {
                index = exports.ordinal(library, recorded)?;
            }
            if u32::from(index) >= exports.functions {
                if let Some(position) = exports.search(library, names, &name)? {
                    hint = Some(position);
                    index = exports.ordinal(library, u32::from(position))?;
                }
            }
            u32::from(index)
        };
        if index >= exports.functions {
            return Ok(None);
        }
        let rva = dll.word(functions + 4 * index as usize);
        let address = dll.image_base().wrapping_add(rva);
        let start = dll.image_base().wrapping_add(exports.address);
        let forwarded = address > start && address < start.wrapping_add(exports.size);
        if !forwarded {
            return Ok(Some(Import {
                address: Some(address),
                hint,
            }));
        }
        let target = dll
            .string_at(rva)
            .ok_or_else(|| BindError::new(&library.name, "an unreadable forwarder"))?
            .to_vec();
        let version = self.image.half(self.image.nt + 0x48);
        let address = self
            .libraries
            .follow(&target, version, &mut self.records, record)?;
        Ok(Some(Import { address, hint }))
    }

    /// Writes what was found for a library all of whose functions exist.
    fn write(
        &mut self,
        descriptor: usize,
        addresses: usize,
        entries: &[u32],
        imports: &[Import],
    ) -> Result<(), BindError> {
        // Forwarders left to the loader form a list: the descriptor holds the position of the
        // first, each one's slot the position of the next, and the last holds -1.
        let mut slots: Vec<u32> = imports.iter().map(|i| i.address.unwrap_or(0)).collect();
        let mut next = u32::MAX;
        for (n, import) in imports.iter().enumerate().rev() {
            if import.address.is_none() {
                slots[n] = next;
                next = n as u32;
            }
        }
        self.set(descriptor + 8, next);

        let bytes: Vec<u8> = slots.iter().flat_map(|s| s.to_le_bytes()).collect();
        let target = self
            .image
            .data
            .get_mut(addresses..addresses + bytes.len())
            .ok_or_else(|| BindError::new(IMAGE, "a truncated import address table"))?;
        if target != bytes {
            target.copy_from_slice(&bytes);
            self.changed = true;
        }
        // The stamp of -1 sends the loader to the table of bound libraries.
        self.set(descriptor + 4, u32::MAX);

        for (&entry, import) in entries.iter().zip(imports) {
            if let Some(hint) = import.hint {
                let at = self
                    .image
                    .bytes_at(entry, 4)
                    .ok_or_else(|| BindError::new(IMAGE, "an unreadable import name"))?;
                set_u16(&mut self.image.data, at, hint);
                self.changed = true;
            }
        }
        Ok(())
    }

    fn set(&mut self, at: usize, value: u32) {
        if self.image.word(at) != value {
            set_u32(&mut self.image.data, at, value);
            self.changed = true;
        }
    }

    fn finish(mut self) -> Result<Bound, BindError> {
        let table = self.records.table()?;
        if let Some(table) = &table {
            let (rva, size) = self.image.directory(pe::BOUND_IMPORTS);
            let old = self.image.table(pe::BOUND_IMPORTS, IMAGE)?;
            let same_size = rva != 0 && size as usize == table.len();
            if !same_size {
                self.changed = true;
            } else {
                let (at, _) = old.ok_or_else(|| {
                    BindError::new(IMAGE, "a table of bound libraries outside the file")
                })?;
                if self.image.data[at..at + table.len()] != table[..] {
                    self.changed = true;
                }
            }
        }
        if !self.changed {
            return Ok(Bound::Unchanged(Unchanged::NothingToWrite));
        }
        if self.complete {
            if let Some(table) = &table {
                if header::store(&mut self.image, table)? {
                    header::protect_imports(&mut self.image);
                }
            }
        }
        header::checksum(&mut self.image);
        Ok(Bound::Image(self.image.data))
    }
}
