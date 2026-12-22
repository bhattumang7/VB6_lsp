//! Lays out what a builder holds and writes the object file.

use std::collections::{BTreeMap, BTreeSet};

use crate::coff::{self, Part, SectionHeader};
use crate::image::Image;
use crate::imports::THUNK_SIZE;
use crate::link::{Place, Referent, Target};
use crate::names::{self, NameTable, Record};
use crate::resources::NameNode;
use crate::section::pad4;
use crate::{sort, ObjectBuilder, ObjectError, SectionId};

/// The record naming the object file, followed by the producer's description.
const DEBUG_TRAILER: &[u8; 50] = b"\x30\x00\x13\x10\x05\x00\x00\x00\x03\x00\x00\x00\x00\x00\x00\x00\x06\x00\x00\x00\
\x36\x26\x1aMicrosoft (R) Visual Basic\x00";
const TEXT_START_FILL: [u8; 4] = [0xE9; 4];
const TEXT_END_FILL: [u8; 4] = [0x9E; 4];
/// `jmp dword ptr [address]`.
const THUNK: [u8; 6] = [0xFF, 0x25, 0, 0, 0, 0];
const UNICODE_CODE_PAGE: u32 = 1200;
/// The first count too large for a section header.
const TOO_MANY_RELOCATIONS: u32 = 0xFFFF;
const SUBDIRECTORY: u32 = 0x8000_0000;
const NAMED_ENTRY: u32 = 0x8000_0000;
const BY_ORDINAL: u32 = 0x8000_0000;
const DESCRIPTOR_SIZE: u32 = 20;

/// Where everything goes, worked out before writing.
struct Layout {
    /// The code and data sections in the order they are written.
    order: Vec<usize>,
    /// The size of each section, by section index.
    sizes: Vec<u32>,
    /// The offset of each code or data section after the thunks; zero for resource sections.
    offsets: Vec<u32>,
    /// The size of the thunks at the start of `.text`.
    thunks: u32,
    places: BTreeSet<Place>,
    type_directories: Vec<u32>,
    name_directories: Vec<u32>,
    data_entries: Vec<u32>,
    data_offsets: Vec<u32>,
    /// The address slot of each import.
    address_slots: Vec<u32>,
    library_names: Vec<u32>,
    /// Where each library's lookup and address tables start, in the order they are written.
    tables: Vec<u32>,
    /// The table slot and name offset of each import by name, in the order they are written.
    named_slots: Vec<(u32, u32)>,
}

impl Layout {
    fn new(object: &ObjectBuilder) -> Result<Self, ObjectError> {
        let sizes = object
            .sections
            .iter()
            .enumerate()
            .map(|(i, section)| section.size(SectionId(i)))
            .collect::<Result<Vec<_>, _>>()?;

        // Higher classes come first, then smaller sections.
        let mut order: Vec<usize> = (0..object.sections.len()).filter(|i| !object.resource_sections.contains(i)).collect();
        let key = |i: usize| (std::cmp::Reverse(object.sections[i].flags & 0xF0), sizes[i] as i32);
        sort::sort_by(&mut order, |&a, &b| key(a).cmp(&key(b)));

        let thunks = pad4(object.imports.count * THUNK_SIZE);
        let mut offsets = vec![0; object.sections.len()];
        let mut offset = 0u32;
        for &i in &order {
            offsets[i] = offset;
            offset = offset.wrapping_add(sizes[i]);
        }

        let mut layout = Layout {
            order,
            sizes,
            offsets,
            thunks,
            places: object.places.clone(),
            type_directories: Vec::new(),
            name_directories: Vec::new(),
            data_entries: vec![0; object.sections.len()],
            data_offsets: vec![0; object.sections.len()],
            address_slots: vec![0; object.imports.count as usize],
            library_names: Vec::new(),
            tables: Vec::new(),
            named_slots: Vec::new(),
        };
        layout.resources(object);
        layout.imports(object);
        Ok(layout)
    }

    fn resources(&mut self, object: &ObjectBuilder) {
        let resources = &object.resources;
        let types = resources.tree.len() as u32;
        let names = resources.name_nodes().count() as u32;
        let leaves = resources.leaves().count() as u32;

        let mut type_directory = 16 + 8 * types;
        let mut name_directory = type_directory + 16 * types + 8 * names;
        let mut data_entry = name_directory + 16 * names + 8 * leaves;
        let mut data = 0;
        for kind in resources.tree.iter().rev() {
            self.type_directories.push(type_directory);
            type_directory += 16 + 8 * kind.names.len() as u32;
            for node in kind.names.iter().rev() {
                self.name_directories.push(name_directory);
                name_directory += 16 + 8 * node.leaves.len() as u32;
                for leaf in node.leaves.iter().rev() {
                    self.places.insert(Place::new(Target::ResourceData, data));
                    self.data_offsets[leaf.section] = data;
                    data += self.sizes[leaf.section];
                    self.data_entries[leaf.section] = data_entry;
                    data_entry += 16;
                }
            }
        }
    }

    fn imports(&mut self, object: &ObjectBuilder) {
        let (library_names, size) = object.imports.names.offsets(Record::Library);
        self.library_names = library_names;
        let base = (size + 1) & !1;
        let mut slot = 0;
        let mut preceding = 0;
        for library in object.imports.ordered() {
            let (names, size) = library.functions.offsets(Record::HintName);
            self.tables.push(slot);
            self.places.insert(Place::new(Target::LookupTable, slot));
            self.places.insert(Place::new(Target::ImportNames, self.library_names[library.name]));
            for function in library.functions.order() {
                if !names::is_number(library.functions.name(function)) {
                    let name = names[function] + preceding + base;
                    self.places.insert(Place::new(Target::ImportNames, name));
                    self.named_slots.push((slot, name));
                }
                if let Some(number) = *library.functions.value(function) {
                    self.address_slots[number as usize] = slot;
                }
                self.places.insert(Place::new(Target::AddressTable, slot));
                slot += 4;
            }
            slot += 4;
            preceding += size;
        }
    }

    /// The section number and value of the symbol for a place.
    fn locate(&self, place: Place) -> (u16, u32) {
        let offset = place.offset as u32;
        match place.target {
            Target::Uninitialized => (Part::Uninitialized.number(), offset),
            Target::Thunks => (Part::Text.number(), offset),
            Target::LookupTable => (Part::ImportLookup.number(), offset),
            Target::AddressTable => (Part::ImportAddress.number(), offset),
            Target::ImportNames => (Part::ImportNames.number(), offset),
            Target::ResourceData => (Part::ResourceData.number(), offset),
            Target::Section(i) => (Part::Text.number(), offset.wrapping_add(self.offsets[i]).wrapping_add(self.thunks)),
        }
    }
}

/// The symbol numbers of named symbols and places.
struct Numbers {
    symbols: Vec<u32>,
    places: BTreeMap<Place, u32>,
}

impl Numbers {
    fn new(object: &ObjectBuilder, layout: &Layout) -> Self {
        let mut next = coff::FIXED_SYMBOLS;
        let mut symbols = vec![0; object.symbols.len()];
        for index in object.symbols.order() {
            symbols[index] = next;
            next += 1;
        }
        let places = layout.places.iter().zip(next..).map(|(&place, number)| (place, number)).collect();
        Numbers { symbols, places }
    }

    fn place(&self, target: Target, offset: u32) -> u32 {
        self.places[&Place::new(target, offset)]
    }
}

struct Writer<'a> {
    object: &'a ObjectBuilder,
    layout: Layout,
    image: Image,
    headers: [SectionHeader; coff::SECTION_COUNT],
}

pub(crate) fn write(object: &ObjectBuilder, file_name: &[u8], timestamp: u32) -> Result<Vec<u8>, ObjectError> {
    let entry = object.entry.ok_or(ObjectError::NoEntryPoint)?;
    let layout = Layout::new(object)?;
    let mut writer = Writer { object, layout, image: Image::default(), headers: Default::default() };
    writer.image.skip(coff::HEADERS_SIZE);
    writer.image.align(4);
    writer.headers[0].data = writer.image.position();
    writer.debug_symbols(file_name.split(|&byte| byte == 0).next().unwrap_or_default());
    writer.close(Part::DebugSymbols);
    writer.code()?;
    writer.resource_directory(timestamp);
    writer.resource_data()?;
    writer.import_tables();
    writer.image.put(&object.directives);
    writer.close(Part::Directives);
    writer.close(Part::Uninitialized);
    let uninitialized = &mut writer.headers[Part::Uninitialized as usize];
    uninitialized.size = object.uninitialized.max(4);
    uninitialized.data = 0;

    let numbers = Numbers::new(object, &writer.layout);
    writer.text_relocations(&numbers);
    writer.resource_relocations(&numbers);
    writer.import_relocations(&numbers);
    let start = writer.layout.offsets.get(entry.section.0).ok_or(ObjectError::NoEntryPoint)?;
    let entry = start.wrapping_add(entry.offset).wrapping_add(writer.layout.thunks);
    writer.symbol_table(&numbers, entry, timestamp);
    Ok(writer.image.finish())
}

impl Writer<'_> {
    /// Ends a section at the position, then starts the next one on a four byte boundary.
    fn close(&mut self, part: Part) {
        let index = part as usize;
        self.headers[index].size = self.image.position() - self.headers[index].data;
        self.image.align(4);
        if let Some(next) = self.headers.get_mut(index + 1) {
            next.data = self.image.position();
        }
    }

    fn u16(&mut self, value: u16) {
        self.image.put(&value.to_le_bytes());
    }

    fn u32(&mut self, value: u32) {
        self.image.put(&value.to_le_bytes());
    }

    fn debug_symbols(&mut self, file_name: &[u8]) {
        let name = &file_name[..file_name.len().min(0xFF)];
        self.u32(2);
        self.u16(name.len() as u16 + 7);
        self.u16(9);
        self.u32(0);
        self.image.put(&[name.len() as u8]);
        self.image.put(name);
        self.image.put(DEBUG_TRAILER);
    }

    /// The thunk area, the sections with their fixups applied, and the two delimiters.
    fn code(&mut self) -> Result<(), ObjectError> {
        self.image.skip((self.object.imports.count * THUNK_SIZE) as usize);
        self.image.align(4);
        for n in 0..self.layout.order.len() {
            let i = self.layout.order[n];
            let section = &self.object.sections[i];
            let data = section.load(SectionId(i))?;
            let start = self.image.position() as usize;
            self.image.put(&data);
            for fixup in section.fixups.iter().rev() {
                let value = match fixup.to {
                    Referent::Import(number) if fixup.relative => {
                        let from = self.layout.thunks.wrapping_add(self.layout.offsets[i]).wrapping_add(fixup.offset);
                        (number * THUNK_SIZE).wrapping_sub(from).wrapping_sub(4)
                    }
                    _ => 0,
                };
                self.image.write_at(start + fixup.offset as usize, &value.to_le_bytes());
            }
        }
        self.close(Part::Text);
        self.image.put(&TEXT_START_FILL);
        self.close(Part::TextStart);
        self.image.put(&TEXT_END_FILL);
        self.close(Part::TextEnd);
        Ok(())
    }

    /// A directory header and its entries: named ones in name order, then numbered ones in
    /// numeric order. Each entry is a name, its string offset table and what it points at.
    fn directory<T: Default>(
        &mut self,
        timestamp: u32,
        mut entries: Vec<(usize, u32)>,
        table: &NameTable<T>,
        strings: (&[u32], u32),
        flag: u32,
    ) {
        sort::sort_by(&mut entries, |&(a, _), &(b, _)| {
            let (a, b) = (table.name(a), table.name(b));
            match (names::is_number(a), names::is_number(b)) {
                (true, false) => std::cmp::Ordering::Greater,
                (false, true) => std::cmp::Ordering::Less,
                // Equal numbers count as ascending.
                (true, true) if names::number(b) < names::number(a) => std::cmp::Ordering::Greater,
                (true, true) => std::cmp::Ordering::Less,
                (false, false) => a.cmp(b),
            }
        });
        let numbered = entries.iter().filter(|&&(name, _)| names::is_number(table.name(name))).count() as u16;
        let named = (entries.len() as u16).wrapping_sub(numbered);
        let (major, minor) = self.object.resource_version;
        self.u32(0);
        self.u32(timestamp);
        self.u16(major);
        self.u16(minor);
        self.u16(named);
        self.u16(numbered);
        let (offsets, base) = strings;
        for (position, (name, target)) in entries.into_iter().enumerate() {
            let name = if position < usize::from(named) {
                offsets[name].wrapping_add(base) | NAMED_ENTRY
            } else {
                names::number(table.name(name))
            };
            self.u32(name);
            self.u32(target | flag);
        }
    }

    fn resource_directory(&mut self, timestamp: u32) {
        let resources = &self.object.resources;
        let (type_offsets, types_size) = resources.types.offsets(Record::ResourceString);
        let (name_offsets, names_size) = resources.names.offsets(Record::ResourceString);
        let (language_offsets, _) = resources.languages.offsets(Record::ResourceString);
        let types = resources.tree.len() as u32;
        let names = resources.name_nodes().count() as u32;
        let leaves = resources.leaves().count() as u32;
        let strings = 16 + 24 * (types + names + leaves);

        let root = resources.tree.iter().rev().zip(&self.layout.type_directories);
        let root = root.map(|(kind, &offset)| (kind.name, offset)).collect();
        self.directory(timestamp, root, &resources.types, (&type_offsets, strings), SUBDIRECTORY);

        let mut name_directories = self.layout.name_directories.clone().into_iter();
        for kind in resources.tree.iter().rev() {
            let entries = kind.names.iter().rev().map(|node| node.name).zip(name_directories.by_ref()).collect();
            let base = strings + types_size;
            self.directory(timestamp, entries, &resources.names, (&name_offsets, base), SUBDIRECTORY);
        }
        for node in resources.name_nodes() {
            let entries = node.leaves.iter().rev().map(|leaf| (leaf.language, self.layout.data_entries[leaf.section])).collect();
            let base = strings + types_size + names_size;
            self.directory(timestamp, entries, &resources.languages, (&language_offsets, base), 0);
        }
        for leaf in resources.leaves() {
            // The data's address is filled in by a relocation.
            for value in [0, self.layout.sizes[leaf.section], UNICODE_CODE_PAGE, 0] {
                self.u32(value);
            }
        }
        self.strings(&resources.types, Record::ResourceString);
        self.strings(&resources.names, Record::ResourceString);
        self.strings(&resources.languages, Record::ResourceString);
        self.close(Part::ResourceDirectory);
        self.image.align(4);
    }

    fn strings<T: Default>(&mut self, table: &NameTable<T>, record: Record) {
        for index in table.order() {
            self.image.put(&record.bytes(table.name(index), table.code_page));
        }
    }

    fn resource_data(&mut self) -> Result<(), ObjectError> {
        for leaf in self.object.resources.leaves() {
            let data = self.object.sections[leaf.section].load(SectionId(leaf.section))?;
            self.image.put(&data);
        }
        self.close(Part::ResourceData);
        Ok(())
    }

    /// The `.idata` sections; also fills in the thunks.
    fn import_tables(&mut self) {
        let imports = &self.object.imports;
        for _ in imports.ordered() {
            self.image.put(&[0; DESCRIPTOR_SIZE as usize]);
        }
        self.close(Part::ImportDirectory);
        self.image.put(&[0; DESCRIPTOR_SIZE as usize]);
        self.close(Part::ImportTerminator);
        for library in imports.ordered() {
            self.lookup_table(&library.functions);
        }
        self.close(Part::ImportLookup);
        let text = self.headers[Part::Text as usize].data;
        for library in imports.ordered() {
            self.lookup_table(&library.functions);
            for function in library.functions.order() {
                if let Some(number) = *library.functions.value(function) {
                    self.image.write_at((text + number * THUNK_SIZE) as usize, &THUNK);
                }
            }
        }
        self.close(Part::ImportAddress);
        self.strings(&imports.names, Record::Library);
        self.image.align(2);
        for library in imports.ordered() {
            self.strings(&library.functions, Record::HintName);
        }
        self.image.align(4);
        self.close(Part::ImportNames);
    }

    fn lookup_table(&mut self, functions: &NameTable<Option<u32>>) {
        for function in functions.order() {
            let name = functions.name(function);
            // A named entry is filled in by a relocation.
            let entry = if names::is_number(name) { names::number(name) | BY_ORDINAL } else { 0 };
            self.u32(entry);
        }
        self.u32(0);
    }

    fn relocation(&mut self, address: u32, symbol: u32, kind: u16) {
        self.image.put(&coff::relocation(address, symbol, kind));
    }

    /// Records where a section's relocations start and how many there are, adding the extended
    /// count record when the header cannot hold it.
    fn start_relocations(&mut self, part: Part, count: u32) {
        let header = &mut self.headers[part as usize];
        header.relocations = self.image.position();
        header.extended = count >= TOO_MANY_RELOCATIONS;
        header.relocation_count = count.min(TOO_MANY_RELOCATIONS) as u16;
        if header.extended {
            self.relocation(count + 1, 0, 0);
        }
    }

    fn text_relocations(&mut self, numbers: &Numbers) {
        let object = self.object;
        self.start_relocations(Part::Text, object.text_relocations);
        for n in 0..self.layout.order.len() {
            let i = self.layout.order[n];
            for fixup in object.sections[i].fixups.iter().rev() {
                let symbol = match fixup.to {
                    Referent::Place(place) => numbers.places[&place],
                    Referent::Import(_) if fixup.relative => continue,
                    Referent::Import(number) => numbers.place(Target::Thunks, number * THUNK_SIZE),
                    Referent::Symbol(index) => numbers.symbols[index],
                };
                let address = self.layout.offsets[i].wrapping_add(fixup.offset).wrapping_add(self.layout.thunks);
                let kind = if fixup.relative { coff::REL_REL32 } else { coff::REL_DIR32 };
                self.relocation(address, symbol, kind);
            }
        }
        for library in object.imports.ordered() {
            for function in library.functions.order() {
                if let Some(number) = *library.functions.value(function) {
                    let slot = self.layout.address_slots[number as usize];
                    let symbol = numbers.place(Target::AddressTable, slot);
                    self.relocation(number * THUNK_SIZE + 2, symbol, coff::REL_DIR32);
                }
            }
        }
    }

    fn resource_relocations(&mut self, numbers: &Numbers) {
        let resources = &self.object.resources;
        self.start_relocations(Part::ResourceDirectory, resources.leaves().count() as u32);
        for leaf in resources.name_nodes().flat_map(|node: &NameNode| node.leaves.iter().rev()) {
            let symbol = numbers.place(Target::ResourceData, self.layout.data_offsets[leaf.section]);
            self.relocation(self.layout.data_entries[leaf.section], symbol, coff::REL_DIR32NB);
        }
    }

    /// The relocations of the import directory and of both import tables. Their counts have no
    /// extended form.
    fn import_relocations(&mut self, numbers: &Numbers) {
        let imports = &self.object.imports;
        self.headers[Part::ImportDirectory as usize].relocations = self.image.position();
        let mut descriptor = 0;
        let mut count = 0u16;
        for (n, library) in imports.ordered().enumerate() {
            let table = self.layout.tables[n];
            let lookup = numbers.place(Target::LookupTable, table);
            self.relocation(descriptor, lookup, coff::REL_DIR32NB);
            let name = numbers.place(Target::ImportNames, self.layout.library_names[library.name]);
            self.relocation(descriptor + 12, name, coff::REL_DIR32NB);
            let address = numbers.place(Target::AddressTable, table);
            self.relocation(descriptor + 16, address, coff::REL_DIR32NB);
            descriptor += DESCRIPTOR_SIZE;
            count = count.wrapping_add(3);
        }
        self.headers[Part::ImportDirectory as usize].relocation_count = count;
        self.table_relocations(numbers, Part::ImportLookup);
        self.table_relocations(numbers, Part::ImportAddress);
    }

    fn table_relocations(&mut self, numbers: &Numbers, part: Part) {
        self.headers[part as usize].relocations = self.image.position();
        for n in 0..self.layout.named_slots.len() {
            let (slot, name) = self.layout.named_slots[n];
            let symbol = numbers.place(Target::ImportNames, name);
            self.relocation(slot, symbol, coff::REL_DIR32NB);
        }
        self.headers[part as usize].relocation_count = self.layout.named_slots.len() as u16;
    }

    /// The symbol and string tables, then the headers that refer to them.
    fn symbol_table(&mut self, numbers: &Numbers, entry: u32, timestamp: u32) {
        let object = self.object;
        let table_start = self.image.position();
        let count = coff::FIXED_SYMBOLS + object.symbols.len() as u32 + self.layout.places.len() as u32;
        let fixed = coff::fixed_symbols(&self.headers, entry);
        self.image.put(&fixed);
        let (strings, strings_size) = object.symbols.offsets(Record::Symbol);
        for index in object.symbols.order() {
            let symbol = object.symbols.value(index);
            let (section, value) = match (symbol.import, symbol.place) {
                (Some(number), _) => (Part::ImportAddress.number(), self.layout.address_slots[number as usize]),
                (None, Some(place)) => self.layout.locate(place),
                (None, None) => (0, 0),
            };
            self.image.put(&coff::named_symbol(strings[index] + 4, value, section));
        }
        for &place in &self.layout.places {
            let (section, value) = self.layout.locate(place);
            let record = coff::place_symbol(numbers.places[&place], value, section);
            self.image.put(&record);
        }
        self.u32(strings_size + 4);
        self.strings(&object.symbols, Record::Symbol);

        let mut headers = coff::file_header(timestamp, table_start, count);
        for (part, header) in Part::ALL.into_iter().zip(&self.headers) {
            headers.extend(coff::section_header(part, header));
        }
        self.image.write_at(0, &headers);
    }
}
