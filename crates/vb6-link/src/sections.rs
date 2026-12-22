//! Gathering input sections into the sections of the image.

use crate::coff;
use crate::resolve::{is_debug, Program, SectionRef};
use crate::{LinkOptions, Version};

/// The input sections with one full name, `$` suffix included.
#[derive(Debug, Clone)]
pub(crate) struct Group {
    pub(crate) name: Vec<u8>,
    pub(crate) members: Vec<SectionRef>,
}

#[derive(Debug, Clone)]
pub(crate) struct OutputSection {
    pub(crate) name: Vec<u8>,
    pub(crate) characteristics: u32,
    /// In name order.
    pub(crate) groups: Vec<Group>,
}

/// The characteristics of the image section that an input section goes to.
fn section_characteristics(name: &[u8], input: u32) -> u32 {
    // Alignment, COMDAT, padding and the relocation overflow mark do not carry over.
    let mut flags = input & 0xFE0F_EFF7 & !0x0002_0000;
    if name == b".debug" {
        flags |= coff::DISCARDABLE;
    }
    if flags & coff::CONTENT == 0 {
        flags |= coff::INITIALIZED;
    }
    if flags & 0xE000_0000 == 0 {
        flags |= if flags & coff::CODE != 0 {
            coff::EXECUTE | coff::READ
        } else {
            coff::READ | coff::WRITE
        };
    }
    flags
}

#[derive(Default)]
struct Sections(Vec<OutputSection>);

impl Sections {
    fn find_or_add(&mut self, name: &[u8], characteristics: u32) -> usize {
        let found = self
            .0
            .iter()
            .position(|s| s.name == name && s.characteristics == characteristics);
        found.unwrap_or_else(|| {
            self.0.push(OutputSection {
                name: name.to_vec(),
                characteristics,
                groups: Vec::new(),
            });
            self.0.len() - 1
        })
    }

    fn named(&self, name: &[u8]) -> Option<usize> {
        self.0.iter().position(|s| s.name == name)
    }

    /// Moves all groups of one section among those of another, keeping name order.
    fn merge(&mut self, from: usize, to: usize) {
        if from == to {
            return;
        }
        let mut moved = std::mem::take(&mut self.0[from].groups);
        let mut groups = std::mem::take(&mut self.0[to].groups);
        groups.append(&mut moved);
        // Stable, so the destination's group comes first among equal names.
        groups.sort_by(|a, b| a.name.cmp(&b.name));
        self.0[to].groups = groups;
    }

    /// Moves all groups of one section after those of another.
    fn append(&mut self, from: usize, to: usize) {
        if from != to {
            let mut moved = std::mem::take(&mut self.0[from].groups);
            self.0[to].groups.append(&mut moved);
        }
    }
}

fn group(groups: &mut Vec<Group>, name: &[u8]) -> usize {
    match groups.binary_search_by(|g| g.name.as_slice().cmp(name)) {
        Ok(found) => found,
        Err(at) => {
            groups.insert(
                at,
                Group {
                    name: name.to_vec(),
                    members: Vec::new(),
                },
            );
            at
        }
    }
}

/// Gathers the input sections, applies the merges and puts the sections in image order.
pub(crate) fn arrange(program: &Program, options: &LinkOptions) -> Vec<OutputSection> {
    let mut sections = Sections::default();
    for (o, object) in program.objects.iter().enumerate() {
        for (s, section) in object.sections.iter().enumerate() {
            if section.removed || is_debug(&section.name) || program.discarded.contains(&(o, s)) {
                continue;
            }
            let name = section
                .name
                .split(|&b| b == b'$')
                .next()
                .unwrap_or_default();
            let flags = section_characteristics(name, section.characteristics);
            let out = sections.find_or_add(name, flags);
            let groups = &mut sections.0[out].groups;
            let g = group(groups, &section.name);
            groups[g].members.push((o, s));
        }
    }
    // Import tables are ordered by the object that provides them.
    for section in &mut sections.0 {
        for group in &mut section.groups {
            if group.name == b".idata$4" || group.name == b".idata$5" {
                group
                    .members
                    .sort_by(|a, b| program.objects[a.0].name.cmp(&program.objects[b.0].name));
            }
        }
    }

    let read_only = coff::INITIALIZED | coff::READ;
    let writable = read_only | coff::WRITE;
    for (name, flags) in [
        (&b".bss"[..], coff::UNINITIALIZED | coff::READ | coff::WRITE),
        (b".rdata", read_only),
        (b".data", writable),
    ] {
        if sections.named(name).is_none() {
            sections.find_or_add(name, flags);
        }
    }

    for (i, (from, to)) in options.merges.iter().enumerate() {
        let earlier = &options.merges[..i];
        if earlier
            .iter()
            .any(|(f, t)| f == from || f == to || t == from)
        {
            unimplemented!("follow chained section merges");
        }
        let Some(from) = sections.named(from.as_bytes()) else {
            continue;
        };
        let flags = sections.0[from].characteristics;
        let to = to.as_bytes();
        let same = sections
            .0
            .iter()
            .position(|s| s.name == to && s.characteristics == flags);
        let target = same
            .or_else(|| sections.named(to))
            .unwrap_or_else(|| sections.find_or_add(to, flags));
        sections.merge(from, target);
    }
    // Where `.rdata` now lives.
    let merged = options.merges.iter().find(|(from, _)| from == ".rdata");
    let name = merged.map_or(".rdata", |(_, to)| to.as_str());
    let Some(rdata) = sections.named(name.as_bytes()) else {
        unimplemented!("place the sections that follow .rdata");
    };
    // Programs for Windows 3.51 and later keep uninitialised data and import tables in the
    // sections of other data.
    let merges_tables = options.subsystem_version
        >= Version {
            major: 3,
            minor: 51,
        };

    // Sections of small or exception data go with the data of the same kind.
    let data = sections.named(b".data").map(|to| (to, writable));
    for (from, to) in [
        (&b".xdata"[..], Some((rdata, read_only))),
        (b".sdata", data),
    ] {
        if let (Some(from), Some((to, flags))) = (sections.named(from), to) {
            if sections.0[from].characteristics == flags {
                sections.merge(from, to);
            }
        }
    }
    if merges_tables {
        if let (Some(bss), Some(data)) = (sections.named(b".bss"), sections.named(b".data")) {
            if sections.0[bss].characteristics | 0xC0 == sections.0[data].characteristics | 0xC0 {
                sections.append(bss, data);
            }
        }
        if let Some(idata) = sections.named(b".idata") {
            let addresses = sections.0[idata]
                .groups
                .iter()
                .position(|g| g.name == b".idata$5");
            if let Some(addresses) = addresses {
                let addresses = sections.0[idata].groups.remove(addresses);
                let groups = &mut sections.0[rdata].groups;
                let at = groups.partition_point(|g| g.name <= addresses.name);
                groups.insert(at, addresses);
                sections.append(idata, rdata);
            }
        }
    }
    if let Some(edata) = sections.named(b".edata") {
        if sections.0[edata].characteristics == read_only {
            sections.append(edata, rdata);
        }
    }

    let mut sections = sections.0;
    sections.retain(|s| {
        s.groups
            .iter()
            .flat_map(|g| &g.members)
            .any(|&(o, n)| program.objects[o].sections[n].size != 0)
    });
    // Paged in first: locked, then code, then uninitialised, then initialised data; what can be
    // discarded comes last. Resources follow everything else.
    sections.sort_by_key(|s| {
        let flags = s.characteristics;
        (
            s.name == b".rsrc",
            flags & coff::DISCARDABLE != 0,
            flags & coff::NOT_PAGED == 0,
            flags & coff::CODE == 0,
            flags & coff::UNINITIALIZED == 0,
            flags & coff::INITIALIZED == 0,
        )
    });
    sections
}
