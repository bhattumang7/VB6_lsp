//! The object table and the project information of a project.

use std::collections::BTreeMap;

use vb6_image::{
    ArenaId, Arenas, Body, BssSymbol, ObjectDescriptor, ObjectStorage, ObjectTable, ProjectInfo,
    Record, Ref, Word,
};

use crate::NameRecords;

/// The descriptor flag of a module that the project adds from a source file.
const PROJECT_MODULE: u32 = 0x1;
/// The descriptor flags of a module whose code is compiled completely: the two-bit compile
/// level, which a built program records at its highest value for every module.
const FULLY_COMPILED: u32 = 0x1_8000;
/// The descriptor flag of a module that has the optional part of the object information.
const OBJECT_MODULE: u32 = 0x2;
/// The descriptor flag of an option that a class module has from the time it is added to a
/// project, and a standard module does not.
const CLASS_OPTION: u32 = 0x10_0000;
/// The descriptor flag of a public class.
const PUBLIC_CLASS: u32 = 0x800;
/// The table's flag word: the option bit and the identifier bit, which is always set.
const TABLE_OPTION: u16 = 4;
const TABLE_HAS_ID: u16 = 8;
/// The last word of the object table.
const TABLE_VERSION: u32 = 2;
/// The most bytes of a description or help file path.
const TEXT_LIMIT: usize = 1022;

/// What the project tables record about a project. Text is in the project's code page.
#[derive(Debug, Clone, Default)]
pub struct ProjectFacts {
    pub name: Vec<u8>,
    pub description: Option<Vec<u8>>,
    pub help_file: Option<Vec<u8>>,
    pub help_context: u32,
    /// The identifier made for this build; all zero when making one failed.
    pub id: [u8; 16],
    /// The project option recorded in the table's flag word.
    pub table_option: bool,
    /// The language of the project.
    pub lcid: u32,
    /// The locale of the user building it, which the project's names are hashed with.
    pub second_lcid: u32,
}

/// The `Option Compare` setting of a module, which its descriptor flags record.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum ModuleOption {
    /// Binary comparison, stated or not.
    #[default]
    Neither,
    /// `Option Compare Text`; adds 0x40.
    TextCompare,
    /// `Option Compare Database`; adds 0x100.
    DatabaseCompare,
}

impl ModuleOption {
    fn flags(self) -> u32 {
        match self {
            ModuleOption::Neither => 0,
            ModuleOption::TextCompare => 0x40,
            ModuleOption::DatabaseCompare => 0x100,
        }
    }
}

/// The descriptor flags of a class module that is not persistable and takes no part in
/// transactions. `public` is what the class's `VB_Exposed` attribute says.
pub fn class_descriptor_flags(option: ModuleOption, public: bool) -> u32 {
    let exposed = if public { PUBLIC_CLASS } else { 0 };
    PROJECT_MODULE | OBJECT_MODULE | FULLY_COMPILED | CLASS_OPTION | exposed | option.flags()
}

/// The descriptor flags of a form module. A form does not have the option a class module has
/// from the time it is added.
pub fn form_descriptor_flags(option: ModuleOption) -> u32 {
    PROJECT_MODULE | OBJECT_MODULE | FULLY_COMPILED | option.flags()
}

/// The data a module's `Static` locals live in.
#[derive(Debug, Clone, Copy)]
pub struct ModuleStatics {
    /// The description of the data.
    pub data: Ref,
    /// Where the data starts in uninitialised storage.
    pub storage: u32,
}

/// What one compiled module puts in its descriptor.
#[derive(Debug, Clone, Copy)]
pub struct ModuleEntry {
    /// The module's object information.
    pub info: Ref,
    /// The description of the module's data.
    pub data: Ref,
    /// Where the module's data starts in uninitialised storage.
    pub storage: u32,
    pub statics: Option<ModuleStatics>,
    pub method_count: u32,
    /// The word at offset 0x24 of the descriptor.
    pub word_24: u32,
    pub option: ModuleOption,
    /// A class module: it has no data storage and lists its methods by name.
    pub class: bool,
    /// A class module that other programs can see.
    pub public: bool,
}

/// The two project records and the text they point at. The records take their places when the
/// project is begun and their content when every module has been compiled.
#[derive(Debug)]
pub struct ProjectTables {
    pub names: NameRecords,
    pub parameter_names: NameRecords,
    table: Ref,
    info: Ref,
    modules: Vec<(Vec<u8>, Ref)>,
    /// The names each class module lists for its procedures, by the module's position.
    method_names: BTreeMap<u16, Vec<Option<Ref>>>,
    project_name: Ref,
    description: Option<Ref>,
    help_file: Option<Ref>,
    facts: ProjectFacts,
}

/// Takes the first place of an arena, to be filled by [`ProjectTables::finish`].
fn reserve(arenas: &mut Arenas, arena: ArenaId) -> Ref {
    let records = &mut arenas.0[arena.0].records;
    let body = Body::Unemitted { kind: 0, len: 0 };
    records.push(Record { name: None, body });
    Ref { arena, record: records.len() - 1, offset: 0 }
}

fn fill(arenas: &mut Arenas, at: Ref, body: Body) {
    arenas.0[at.arena.0].records[at.record].body = body;
}

impl ProjectTables {
    /// `project` and `project_info` are the arenas of the two records, and `modules` the module
    /// names in the project's order.
    pub fn begin(
        arenas: &mut Arenas,
        project: ArenaId,
        project_info: ArenaId,
        facts: ProjectFacts,
        modules: &[Vec<u8>],
    ) -> Self {
        let table = reserve(arenas, project);
        let info = reserve(arenas, project_info);
        let mut names = NameRecords::new(project);
        let modules = modules.iter().map(|name| (name.clone(), names.intern(arenas, name))).collect();
        let project_name = names.intern(arenas, &facts.name);
        let mut texts = NameRecords::texts(project_info);
        let mut text = |value: &Option<Vec<u8>>| {
            value.as_ref().map(|value| {
                if value.len() > TEXT_LIMIT {
                    unimplemented!("a project description or help file path over 1022 bytes");
                }
                texts.intern(arenas, value)
            })
        };
        let description = text(&facts.description);
        let help_file = text(&facts.help_file);
        ProjectTables {
            names,
            parameter_names: NameRecords::parameters(project),
            table,
            info,
            modules,
            method_names: BTreeMap::new(),
            project_name,
            description,
            help_file,
            facts,
        }
    }

    /// Where the object table is.
    pub fn object_table(&self) -> Ref {
        self.table
    }

    /// Where the descriptor of the module at `index` is.
    pub fn descriptor(&self, index: u16) -> Ref {
        Ref { offset: 0x54 + 0x30 * u32::from(index), ..self.table }
    }

    /// What the class module at `index` lists for its procedures: one item per procedure in
    /// declaration order, set for those that are `Public`. Their number is the module's
    /// `method_count`.
    pub fn set_method_names(&mut self, index: u16, names: Vec<Option<Ref>>) {
        self.method_names.insert(index, names);
    }

    /// Fills the two records. `entries` has one item per module, in the project's order.
    pub fn finish(mut self, arenas: &mut Arenas, entries: &[ModuleEntry]) {
        assert_eq!(entries.len(), self.modules.len(), "one entry per module");
        let count = u16::try_from(entries.len()).expect("fewer than 0x10000 modules");
        let objects = entries
            .iter()
            .zip(&self.modules)
            .zip(0u16..)
            .map(|((entry, (module, name)), index)| {
                let symbol = [b"_", module.as_slice()].concat();
                ObjectDescriptor {
                    info: Some(entry.info),
                    public_bytes: Some(entry.data),
                    static_bytes: entry.statics.map(|statics| statics.data),
                    storage: (!entry.class).then(|| ObjectStorage {
                        public: BssSymbol { offset: entry.storage, name: Some(symbol) },
                        statics: entry.statics.map(|statics| statics.storage),
                    }),
                    name: Some(*name),
                    method_count: entry.method_count,
                    method_names: entry
                        .class
                        .then(|| self.method_names.remove(&index).unwrap_or_default()),
                    header_24: entry.word_24,
                    flags: if entry.class {
                        class_descriptor_flags(entry.option, entry.public)
                    } else {
                        PROJECT_MODULE | FULLY_COMPILED | entry.option.flags()
                    },
                    header_2c: 0,
                }
            })
            .collect();

        let facts = &self.facts;
        let mut header_18 = [0; 0x12];
        let mut flags = TABLE_HAS_ID;
        if facts.table_option {
            flags |= TABLE_OPTION;
        }
        header_18[..16].copy_from_slice(&facts.id);
        header_18[16..].copy_from_slice(&flags.to_le_bytes());
        let mut header_2c = [0; 4];
        header_2c[..2].copy_from_slice(&count.to_le_bytes());
        let mut header_44 = [0; 0x10];
        for (at, value) in [(0, facts.lcid), (4, facts.second_lcid), (12, TABLE_VERSION)] {
            header_44[at..at + 4].copy_from_slice(&value.to_le_bytes());
        }
        let table = ObjectTable {
            project_info: Some(self.info),
            header_18,
            header_2c,
            project_name: Some(self.project_name),
            header_44,
            objects,
            ..ObjectTable::default()
        };
        fill(arenas, self.table, Body::ObjectTable(table));

        let mut header_08 = [0; 8];
        header_08[..4].fill(0xFF);
        let mut header_20 = [0xFF; 8];
        header_20[4..].copy_from_slice(&facts.help_context.to_le_bytes());
        let info = ProjectInfo {
            object_table: self.table,
            header_08,
            modules: vec![Word::Value(u32::MAX); 2 * usize::from(count)],
            header_14: [0; 4],
            link_18: self.description,
            link_1c: self.help_file,
            header_20,
        };
        fill(arenas, self.info, Body::ProjectInfo(info));
    }
}
