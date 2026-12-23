use vb6_compile::{ModuleEntry, ModuleOption, ProjectFacts, ProjectTables};
use vb6_image::{ArenaId, Arenas, Body, CopyKind, ObjectTable, ProjectInfo, Ref, TypeArena, Word};
use vb6_object::{ObjectBuilder, SectionFlags};

fn arenas() -> (Arenas, ArenaId, ArenaId) {
    let mut object = ObjectBuilder::new(b"rt");
    let mut arenas = Arenas::default();
    let mut add = |arenas: &mut Arenas| {
        arenas.push(TypeArena { section: object.add_section(SectionFlags(1)), records: Vec::new() })
    };
    let (project, info) = (add(&mut arenas), add(&mut arenas));
    (arenas, project, info)
}

fn at(arena: ArenaId, record: usize) -> Ref {
    Ref { arena, record, offset: 0 }
}

fn copies(arenas: &Arenas, arena: ArenaId) -> Vec<(CopyKind, Vec<u8>)> {
    arenas.0[arena.0].records[1..]
        .iter()
        .map(|record| match &record.body {
            Body::Copy { kind, data } => (*kind, data.clone()),
            other => panic!("not copied data: {other:?}"),
        })
        .collect()
}

fn table(arenas: &Arenas, arena: ArenaId) -> &ObjectTable {
    match &arenas.0[arena.0].records[0].body {
        Body::ObjectTable(table) => table,
        other => panic!("not the object table: {other:?}"),
    }
}

fn info(arenas: &Arenas, arena: ArenaId) -> &ProjectInfo {
    match &arenas.0[arena.0].records[0].body {
        Body::ProjectInfo(info) => info,
        other => panic!("not the project information: {other:?}"),
    }
}

fn entry(arena: ArenaId, number: usize, option: ModuleOption) -> ModuleEntry {
    ModuleEntry {
        info: at(arena, 10 + number),
        data: at(arena, 20 + number),
        storage: 0x100 * number as u32,
        method_count: 5 + number as u32,
        statics: None,
        word_24: 7 + number as u32,
        option,
        class: false,
        public: false,
    }
}

#[test]
fn two_modules_with_all_the_texts() {
    let (mut arenas, project, project_info) = arenas();
    let facts = ProjectFacts {
        name: b"Proj".to_vec(),
        description: Some(b"text".to_vec()),
        help_file: Some(b"h.chm".to_vec()),
        help_context: 0x1234,
        id: [9; 16],
        table_option: true,
        lcid: 0x409,
        second_lcid: 0x40C,
    };
    let tables =
        ProjectTables::begin(&mut arenas, project, project_info, facts, &[b"A".to_vec(), b"Module2".to_vec()]);
    assert_eq!(tables.object_table(), at(project, 0));
    assert_eq!(tables.descriptor(0), Ref { arena: project, record: 0, offset: 0x54 });
    assert_eq!(tables.descriptor(1), Ref { arena: project, record: 0, offset: 0x84 });
    tables.finish(
        &mut arenas,
        &[entry(project, 0, ModuleOption::TextCompare), entry(project, 1, ModuleOption::DatabaseCompare)],
    );

    assert_eq!(
        copies(&arenas, project),
        [
            (CopyKind::Type2, b"A\0\0\0".to_vec()),
            (CopyKind::Type2, b"Module2\0".to_vec()),
            (CopyKind::Type2, b"Proj\0\0\0\0".to_vec()),
        ]
    );
    assert_eq!(
        copies(&arenas, project_info),
        [(CopyKind::Type8, b"text\0\0\0\0".to_vec()), (CopyKind::Type8, b"h.chm\0\0\0".to_vec())]
    );

    let table = table(&arenas, project);
    assert_eq!(table.project_info, Some(at(project_info, 0)));
    assert_eq!(table.project_name, Some(at(project, 3)));
    assert_eq!(table.header_10, [0; 4]);
    assert_eq!(table.header_18[..16], [9; 16]);
    assert_eq!(table.header_18[16..], [0x0C, 0]);
    assert_eq!(table.header_2c, [2, 0, 0, 0]);
    assert_eq!(table.header_36, [0; 2]);
    assert_eq!(table.header_44, [9, 4, 0, 0, 0x0C, 4, 0, 0, 0, 0, 0, 0, 2, 0, 0, 0]);
    assert_eq!(table.objects.len(), 2);
    for (number, (object, symbol, flags)) in
        [(&table.objects[0], &b"_A"[..], 0x1_8041), (&table.objects[1], &b"_Module2"[..], 0x1_8101)]
            .into_iter()
            .enumerate()
    {
        assert_eq!(object.info, Some(at(project, 10 + number)));
        assert_eq!(object.public_bytes, Some(at(project, 20 + number)));
        assert_eq!(object.static_bytes, None);
        let storage = object.storage.as_ref().expect("a module has storage");
        assert_eq!(storage.public.offset, 0x100 * number as u32);
        assert_eq!(storage.public.name.as_deref(), Some(symbol));
        assert_eq!(storage.statics, None);
        assert_eq!(object.name, Some(at(project, 1 + number)));
        assert_eq!(object.method_count, 5 + number as u32);
        assert_eq!(object.method_names, None);
        assert_eq!((object.header_24, object.flags, object.header_2c), (7 + number as u32, flags, 0));
    }

    let info = info(&arenas, project_info);
    assert_eq!(info.object_table, at(project, 0));
    assert_eq!(info.header_08, [0xFF, 0xFF, 0xFF, 0xFF, 0, 0, 0, 0]);
    assert_eq!(info.modules, vec![Word::Value(u32::MAX); 4]);
    assert_eq!(info.header_14, [0; 4]);
    assert_eq!(info.link_18, Some(at(project_info, 1)));
    assert_eq!(info.link_1c, Some(at(project_info, 2)));
    assert_eq!(info.header_20, [0xFF, 0xFF, 0xFF, 0xFF, 0x34, 0x12, 0, 0]);
}

#[test]
fn a_project_without_texts_or_identifier() {
    let (mut arenas, project, project_info) = arenas();
    let facts = ProjectFacts { name: b"M".to_vec(), ..ProjectFacts::default() };
    // The module and the project share the name record.
    let tables = ProjectTables::begin(&mut arenas, project, project_info, facts, &[b"M".to_vec()]);
    tables.finish(&mut arenas, &[entry(project, 0, ModuleOption::Neither)]);
    assert_eq!(copies(&arenas, project), [(CopyKind::Type2, b"M\0\0\0".to_vec())]);
    assert_eq!(copies(&arenas, project_info), []);
    let table = table(&arenas, project);
    // A zero identifier still counts as one.
    assert_eq!(table.header_18[..16], [0; 16]);
    assert_eq!(table.header_18[16..], [8, 0]);
    assert_eq!(table.project_name, Some(at(project, 1)));
    assert_eq!(table.objects[0].name, Some(at(project, 1)));
    assert_eq!(table.objects[0].flags, 0x1_8001);
    let info = info(&arenas, project_info);
    assert_eq!((info.link_18, info.link_1c), (None, None));
    assert_eq!(info.header_20, [0xFF, 0xFF, 0xFF, 0xFF, 0, 0, 0, 0]);
}

#[test]
#[should_panic(expected = "1022")]
fn a_very_long_description_is_not_supported() {
    let (mut arenas, project, project_info) = arenas();
    let facts = ProjectFacts { description: Some(vec![b'a'; 1023]), ..ProjectFacts::default() };
    ProjectTables::begin(&mut arenas, project, project_info, facts, &[]);
}

#[test]
fn a_class_module_has_no_data_storage_and_lists_its_methods() {
    let (mut arenas, project, project_info) = arenas();
    let facts = ProjectFacts { name: b"P".to_vec(), ..ProjectFacts::default() };
    let tables = ProjectTables::begin(&mut arenas, project, project_info, facts, &[b"Class1".to_vec()]);
    let class = ModuleEntry { class: true, method_count: 0, ..entry(project, 0, ModuleOption::TextCompare) };
    tables.finish(&mut arenas, &[class]);

    let object = &table(&arenas, project).objects[0];
    assert_eq!(object.info, Some(at(project, 10)));
    assert_eq!(object.public_bytes, Some(at(project, 20)));
    assert_eq!(object.static_bytes, None);
    assert!(object.storage.is_none());
    assert_eq!(object.name, Some(at(project, 1)));
    assert_eq!(object.method_count, 0);
    assert_eq!(object.method_names, Some(Vec::new()));
    assert_eq!((object.header_24, object.flags, object.header_2c), (7, 0x0011_8043, 0));
}
