//! Loading objects and library members, and binding symbol names.

use std::collections::{BTreeMap, BTreeSet};

use crate::archive::{Archive, MAGIC};
use crate::coff::{self, Object, Section, Symbol};
use crate::{LinkError, LinkOptions, Unresolved};

/// The base of the image, as a symbol programs can refer to.
const IMAGE_BASE: &[u8] = b"___ImageBase";
const IMPORT_PREFIX: &[u8] = b"__imp_";

/// A name that is still a weak external.
struct Weak {
    name: Vec<u8>,
    /// The name it takes the definition of.
    default: Vec<u8>,
    no_library: bool,
    library: bool,
    alias: bool,
}

/// A section of a loaded object.
pub(crate) type SectionRef = (usize, usize);

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Definition {
    Section { at: SectionRef, value: u32 },
    Absolute(u32),
    ImageBase,
}

pub(crate) struct Program {
    /// The command line objects, then library members in the order they were loaded.
    pub(crate) objects: Vec<Object>,
    /// Where the objects the linker makes for exports go.
    pub(crate) command_line_objects: usize,
    /// An object of the linker's own, which is not listed among the tools that built the image.
    pub(crate) linker_object: Option<usize>,
    pub(crate) globals: BTreeMap<Vec<u8>, Definition>,
    /// The object that defines each name.
    definers: BTreeMap<Vec<u8>, String>,
    /// Every name met so far.
    seen: BTreeSet<Vec<u8>>,
    /// In the order they were first declared.
    weak: Vec<Weak>,
    pub(crate) exports: Vec<Vec<u8>>,
    pub(crate) entry: Vec<u8>,
    /// Sections dropped because nothing refers to them.
    pub(crate) discarded: BTreeSet<SectionRef>,
}

pub(crate) fn text(name: &[u8]) -> String {
    String::from_utf8_lossy(name).into_owned()
}

impl Program {
    pub(crate) fn load(options: &LinkOptions, inputs: &[crate::Input]) -> Result<Self, LinkError> {
        let mut entry = options.entry.as_bytes().to_vec();
        if !entry.starts_with(b"?") {
            entry.insert(0, b'_');
        }
        let mut program = Program {
            objects: Vec::new(),
            command_line_objects: 0,
            linker_object: None,
            globals: BTreeMap::new(),
            definers: BTreeMap::new(),
            seen: BTreeSet::new(),
            weak: Vec::new(),
            exports: Vec::new(),
            entry,
            discarded: BTreeSet::new(),
        };
        let mut libraries = Vec::new();
        for input in inputs {
            if input.data.starts_with(MAGIC) {
                libraries.push(Archive::open(&input.name, &input.data)?);
            } else {
                program.add(coff::parse(&input.name, &input.data)?)?;
            }
        }
        program.command_line_objects = program.objects.len();
        // Weak externals that no library is searched for can be settled by what was given;
        // the others only once the libraries have been searched.
        program.settle_weak(|w| w.no_library);
        program.search(&libraries)?;
        program.settle_weak(|w| w.alias || w.library);
        program.settle_weak(|w| w.no_library);
        Ok(program)
    }

    /// Loads members until no library defines a name that is still wanted.
    fn search(&mut self, libraries: &[Archive<'_>]) -> Result<(), LinkError> {
        let mut loaded = BTreeSet::new();
        loop {
            let mut changed = false;
            for (n, library) in libraries.iter().enumerate() {
                loop {
                    let wanted = self.wanted();
                    let member = wanted
                        .iter()
                        .filter_map(|name| library.index.get(name))
                        .find(|&&offset| !loaded.contains(&(n, offset)));
                    let Some(&offset) = member else { break };
                    loaded.insert((n, offset));
                    let (name, data) = library.member(offset)?;
                    self.add(coff::parse(&name, data)?)?;
                    changed = true;
                }
            }
            if !changed {
                return Ok(());
            }
        }
    }

    /// Gives the chosen weak externals the definitions of their defaults, the latest declared
    /// first.
    fn settle_weak(&mut self, chosen: impl Fn(&Weak) -> bool) {
        for weak in self.weak.iter().rev().filter(|w| chosen(w)) {
            let Some(&definition) = self.globals.get(&weak.default) else {
                continue;
            };
            self.globals.insert(weak.name.clone(), definition);
            if let Some(definer) = self.definers.get(&weak.default) {
                self.definers.insert(weak.name.clone(), definer.clone());
            }
        }
    }

    /// Records a weak external. The first declaration of a name that nothing referred to
    /// counts, and a later alias overrides it while the name has no definition.
    fn declare_weak(
        &mut self,
        object: &Object,
        symbol: &Symbol,
        new: bool,
    ) -> Result<(), LinkError> {
        let fail = || LinkError::Malformed {
            object: object.name.clone(),
            reason: "bad weak external",
        };
        if self.globals.contains_key(&symbol.name) {
            return Ok(());
        }
        let Some((tag, search)) = symbol.weak else {
            return Err(fail());
        };
        if !new && search != coff::WEAK_ALIAS {
            return Ok(());
        }
        let default = object.symbols.get(tag).and_then(Option::as_ref);
        let default = default.ok_or_else(fail)?.name.clone();
        if !(coff::WEAK_NO_LIBRARY..=coff::WEAK_ALIAS).contains(&search) {
            return Ok(());
        }
        self.seen.insert(default.clone());
        let at = match self.weak.iter().position(|w| w.name == symbol.name) {
            Some(at) => at,
            None => {
                self.weak.push(Weak {
                    name: symbol.name.clone(),
                    default: Vec::new(),
                    no_library: false,
                    library: false,
                    alias: false,
                });
                self.weak.len() - 1
            }
        };
        let weak = &mut self.weak[at];
        weak.default = default;
        weak.no_library |= search == coff::WEAK_NO_LIBRARY;
        weak.library |= search == coff::WEAK_LIBRARY;
        weak.alias |= search == coff::WEAK_ALIAS;
        Ok(())
    }

    /// An ordinary reference or a definition. A reference cancels all but an alias; a
    /// definition cancels that too.
    fn cancel_weak(&mut self, name: &[u8], defines: bool) {
        self.weak.retain_mut(|w| {
            if w.name != name {
                return true;
            }
            w.no_library = false;
            w.library = false;
            w.alias &= !defines;
            w.alias
        });
    }

    /// The names referred to and not defined, in name order.
    fn wanted(&self) -> BTreeSet<Vec<u8>> {
        let references = self.objects.iter().flat_map(|object| {
            object
                .symbols
                .iter()
                .flatten()
                .filter(|s| is_reference(s))
                .map(|s| &s.name)
        });
        let exports = self
            .exports
            .iter()
            .filter(|name| !self.globals.contains_key(*name));
        references
            .cloned()
            .chain(exports.map(|name| internal_name(name)))
            .chain(Some(self.entry.clone()))
            .filter(|name| !self.globals.contains_key(name))
            .filter(|name| {
                !self
                    .weak
                    .iter()
                    .any(|w| (w.no_library || w.alias) && w.name == *name)
            })
            .collect()
    }

    /// Adds an object: settles its COMDAT sections, its definitions and its directives.
    fn add(&mut self, mut object: Object) -> Result<(), LinkError> {
        let index = self.objects.len();
        self.select_comdats(index, &mut object)?;
        for symbol in object.symbols.iter().flatten() {
            if !is_linked_by_name(symbol) {
                continue;
            }
            let new = self.seen.insert(symbol.name.clone());
            if symbol.class == coff::CLASS_WEAK_EXTERNAL {
                self.declare_weak(&object, symbol, new)?;
                continue;
            }
            let defines = symbol.section != coff::UNDEFINED_SECTION;
            if !new {
                self.cancel_weak(&symbol.name, defines);
            }
            if !defines {
                continue;
            }
            let definition = if symbol.section == coff::ABSOLUTE_SECTION {
                Definition::Absolute(symbol.value)
            } else if symbol.section < 0 {
                continue;
            } else {
                let section = symbol.section as usize - 1;
                if object.sections[section].removed {
                    continue;
                }
                Definition::Section {
                    at: (index, section),
                    value: symbol.value,
                }
            };
            if let Some(first) = self
                .definers
                .insert(symbol.name.clone(), object.name.clone())
            {
                return Err(LinkError::DuplicateSymbol {
                    symbol: text(&symbol.name),
                    first,
                    second: object.name.clone(),
                });
            }
            self.globals.insert(symbol.name.clone(), definition);
        }
        for section in &object.sections {
            if section.name == b".drectve" && section.characteristics & coff::INFO != 0 {
                self.directives(&section.data);
            }
        }
        self.objects.push(object);
        Ok(())
    }

    /// Removes the COMDAT sections an earlier object already provides.
    fn select_comdats(&mut self, index: usize, object: &mut Object) -> Result<(), LinkError> {
        for n in 0..object.sections.len() {
            let Some(comdat) = object.sections[n].comdat else {
                continue;
            };
            if comdat.selection == coff::SELECT_ASSOCIATIVE || object.sections[n].removed {
                continue;
            }
            // The first symbol of the section after the section symbol names it.
            let named = object
                .symbols
                .iter()
                .flatten()
                .filter(|s| s.section == n as i32 + 1)
                .nth(1)
                .filter(|s| s.class == coff::CLASS_EXTERNAL);
            let Some(symbol) = named else { continue };
            let Some(&Definition::Section { at, .. }) = self.globals.get(&symbol.name) else {
                continue;
            };
            if at.0 == index {
                continue;
            }
            let old = &self.objects[at.0].sections[at.1];
            let Some(old_comdat) = old.comdat else {
                continue;
            };
            let new = &object.sections[n];
            if old_comdat.selection != comdat.selection {
                unimplemented!("combine COMDAT sections that ask for different selections");
            }
            let keep_old = match comdat.selection {
                coff::SELECT_NO_DUPLICATES => false,
                coff::SELECT_ANY => true,
                coff::SELECT_SAME_SIZE => old.size == new.size,
                coff::SELECT_EXACT_MATCH => old.size == new.size && old.data == new.data,
                _ => {
                    if new.size > old.size {
                        unimplemented!("replace a COMDAT section by a larger one");
                    }
                    true
                }
            };
            if !keep_old {
                return Err(LinkError::DuplicateSymbol {
                    symbol: text(&symbol.name),
                    first: self.objects[at.0].name.clone(),
                    second: object.name.clone(),
                });
            }
            object.sections[n].removed = true;
        }
        // Associated sections go when their section goes.
        loop {
            let gone = object.sections.iter().position(|s| {
                !s.removed
                    && s.comdat.is_some_and(|c| {
                        c.selection == coff::SELECT_ASSOCIATIVE && object.sections[c.parent].removed
                    })
            });
            match gone {
                Some(n) => object.sections[n].removed = true,
                None => return Ok(()),
            }
        }
    }

    fn directives(&mut self, data: &[u8]) {
        let words = data.split(|&b| b == b' ' || b == b'\t' || b == 0 || b == b'\r' || b == b'\n');
        for word in words.filter(|w| !w.is_empty()) {
            let export = word
                .split_first()
                .filter(|(&lead, rest)| {
                    (lead == b'-' || lead == b'/')
                        && rest.len() > 7
                        && rest[..7].eq_ignore_ascii_case(b"export:")
                })
                .map(|(_, rest)| &rest[7..]);
            let Some(name) = export else {
                unimplemented!("object file directive {}", text(word));
            };
            if name.iter().any(|&b| matches!(b, b',' | b'=' | b'@' | b'"')) {
                unimplemented!("export with a specification: {}", text(name));
            }
            if !self.exports.iter().any(|e| e == name) {
                self.exports.push(name.to_vec());
            }
        }
    }

    /// Makes an address slot for each `__imp_` name that refers to a symbol of the program.
    pub(crate) fn add_import_pointers(&mut self) {
        let wanted = self.wanted();
        let targets: Vec<(&Vec<u8>, &[u8])> = wanted
            .iter()
            .filter_map(|name| {
                let target = name.strip_prefix(IMPORT_PREFIX)?;
                self.globals.contains_key(target).then_some((name, target))
            })
            .collect();
        if targets.is_empty() {
            return;
        }
        let index = self.objects.len();
        let mut object = Object {
            name: "linker".to_string(),
            ..Object::default()
        };
        let mut relocations = Vec::new();
        let mut slots = Vec::new();
        for (n, (name, target)) in targets.into_iter().enumerate() {
            let offset = 4 * n as u32;
            relocations.push(coff::Relocation {
                offset,
                symbol: n,
                kind: coff::REL_DIR32,
            });
            object.symbols.push(Some(Symbol {
                name: target.to_vec(),
                value: 0,
                section: coff::UNDEFINED_SECTION,
                class: coff::CLASS_EXTERNAL,
                weak: None,
            }));
            slots.push((name.clone(), offset));
        }
        for (name, offset) in slots {
            self.globals.insert(
                name,
                Definition::Section {
                    at: (index, 0),
                    value: offset,
                },
            );
        }
        let size = 4 * relocations.len() as u32;
        object.sections.push(Section {
            name: b".rdata".to_vec(),
            characteristics: coff::INITIALIZED | coff::READ | 0x0030_0000,
            data: vec![0; size as usize],
            size,
            relocations,
            comdat: None,
            removed: false,
        });
        self.linker_object = Some(index);
        self.objects.push(object);
    }

    /// Defines the linker's own names and reports every reference that is still open.
    pub(crate) fn check_resolved(&mut self, options: &LinkOptions) -> Result<(), LinkError> {
        if !self.globals.contains_key(IMAGE_BASE) && self.wanted().contains(IMAGE_BASE) {
            self.globals
                .insert(IMAGE_BASE.to_vec(), Definition::ImageBase);
        }
        if !self.globals.contains_key(&self.entry) {
            return Err(LinkError::MissingEntry(options.entry.clone()));
        }
        if self
            .weak
            .iter()
            .any(|w| !self.globals.contains_key(&w.name))
        {
            unimplemented!("report a weak external that is left without a definition");
        }
        let mut unresolved: Vec<Unresolved> = Vec::new();
        let mut seen = BTreeSet::new();
        for (n, object) in self.objects.iter().enumerate() {
            for symbol in object.symbols.iter().flatten().filter(|s| is_reference(s)) {
                if !self.globals.contains_key(&symbol.name) && seen.insert((n, &symbol.name)) {
                    unresolved.push(Unresolved {
                        symbol: text(&symbol.name),
                        object: object.name.clone(),
                    });
                }
            }
        }
        if unresolved.is_empty() {
            Ok(())
        } else {
            Err(LinkError::Unresolved(unresolved))
        }
    }

    /// The definition a symbol of an object stands for.
    pub(crate) fn definition(&self, object: usize, symbol: usize) -> Result<Definition, LinkError> {
        let fail = |reason| LinkError::Malformed {
            object: self.objects[object].name.clone(),
            reason,
        };
        let symbol = self.objects[object].symbols[symbol]
            .as_ref()
            .ok_or_else(|| fail("missing symbol"))?;
        if is_linked_by_name(symbol) {
            return self
                .globals
                .get(&symbol.name)
                .copied()
                .ok_or_else(|| fail("undefined symbol"));
        }
        match symbol.section {
            coff::ABSOLUTE_SECTION => Ok(Definition::Absolute(symbol.value)),
            s if s > 0 => Ok(Definition::Section {
                at: (object, s as usize - 1),
                value: symbol.value,
            }),
            _ => Err(fail("relocation against a symbol without a place")),
        }
    }

    /// Drops the COMDAT sections that nothing reachable refers to.
    pub(crate) fn discard_unreferenced(&mut self, options: &LinkOptions) {
        if !options.remove_unreferenced {
            return;
        }
        let mut live = BTreeSet::new();
        let mut pending = Vec::new();
        for (o, object) in self.objects.iter().enumerate() {
            for (s, section) in object.sections.iter().enumerate() {
                if section.comdat.is_none() && !section.removed && !is_debug(&section.name) {
                    pending.push((o, s));
                }
            }
        }
        if let Some(&Definition::Section { at, .. }) = self.globals.get(&self.entry) {
            pending.push(at);
        }
        while let Some(at) = pending.pop() {
            if !live.insert(at) {
                continue;
            }
            let object = &self.objects[at.0];
            for relocation in &object.sections[at.1].relocations {
                if let Ok(Definition::Section { at, .. }) = self.definition(at.0, relocation.symbol)
                {
                    pending.push(at);
                }
            }
            for (s, section) in object.sections.iter().enumerate() {
                let associated = section
                    .comdat
                    .is_some_and(|c| c.selection == coff::SELECT_ASSOCIATIVE && c.parent == at.1);
                if associated && !section.removed {
                    pending.push((at.0, s));
                }
            }
        }
        for (o, object) in self.objects.iter().enumerate() {
            for (s, section) in object.sections.iter().enumerate() {
                if section.comdat.is_some() && !live.contains(&(o, s)) {
                    self.discarded.insert((o, s));
                }
            }
        }
        self.refuse_identical_sections(&live);
    }

    /// Identical COMDAT sections would be folded into one.
    fn refuse_identical_sections(&self, live: &BTreeSet<SectionRef>) {
        let mut seen = Vec::new();
        for &(o, s) in live {
            let section = &self.objects[o].sections[s];
            if section.removed
                || section
                    .comdat
                    .is_none_or(|c| c.selection == coff::SELECT_ASSOCIATIVE)
            {
                continue;
            }
            let references: Vec<_> = section
                .relocations
                .iter()
                .map(|r| (r.offset, r.kind, self.definition(o, r.symbol).ok()))
                .collect();
            let key = (
                section.characteristics,
                section.size,
                section.data.clone(),
                references,
            );
            if seen.contains(&key) {
                unimplemented!("fold identical COMDAT sections");
            }
            seen.push(key);
        }
    }
}

fn is_linked_by_name(symbol: &Symbol) -> bool {
    matches!(
        symbol.class,
        coff::CLASS_EXTERNAL | coff::CLASS_WEAK_EXTERNAL
    )
}

fn is_reference(symbol: &Symbol) -> bool {
    is_linked_by_name(symbol) && symbol.section == coff::UNDEFINED_SECTION
}

/// The decorated form of a name given without one.
pub(crate) fn internal_name(name: &[u8]) -> Vec<u8> {
    match name.first() {
        Some(b'?' | b'@') => name.to_vec(),
        _ => [b"_", name].concat(),
    }
}

/// Debug sections are left out of an image without debug information.
pub(crate) fn is_debug(name: &[u8]) -> bool {
    name == b".debug" || name.starts_with(b".debug$")
}
