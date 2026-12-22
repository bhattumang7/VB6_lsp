//! The object table and the project information record.

mod common;

use common::*;
use vb6_image::*;
use vb6_object::SectionId;

fn t(i: usize) -> Option<Ref> {
    Some(to(TARGETS, i, 0))
}

fn u(value: u32) -> [u8; 4] {
    value.to_le_bytes()
}

fn module_object() -> ObjectDescriptor {
    ObjectDescriptor {
        info: t(0),
        public_bytes: t(1),
        static_bytes: None,
        storage: Some(ObjectStorage { public: BssSymbol { offset: 0x700, name: Some("g".into()) }, statics: Some(0x720) }),
        name: t(2),
        method_count: 0x0009_0002,
        method_names: Some(vec![t(3), None]),
        header_24: 0x2424,
        flags: 0x18001,
        header_2c: 0x2C2C,
    }
}

fn table() -> ObjectTable {
    ObjectTable {
        project_info: t(1),
        header_10: [1, 2, 3, 4],
        header_18: [7; 0x12],
        header_2c: [8; 4],
        header_36: [9; 2],
        project_name: t(2),
        header_44: [5; 0x10],
        objects: vec![module_object(), ObjectDescriptor { flags: 2, ..Default::default() }],
    }
}

#[test]
fn object_table_bytes_and_fixups() {
    let (out, events) = emit(false, vec![record("o", Body::ObjectTable(table()))]);
    let mut expected = Vec::new();
    expected.extend([0; 8]);
    expected.extend([0xFF; 8]);
    expected.extend([1, 2, 3, 4, 0, 0, 0, 0]);
    expected.extend([7; 0x12]);
    expected.extend([2, 0]);
    expected.extend([8; 4]);
    expected.extend([0; 6]);
    expected.extend([9; 2]);
    expected.extend([0; 12]);
    expected.extend([5; 0x10]);
    assert_eq!(expected.len(), 0x54);
    for (count, header_24, flags, header_2c) in [(0x0009_0002, 0x2424, 0x18001, 0x2C2C), (0, 0, 2, 0)] {
        expected.extend([0xFF; 8]);
        expected.extend([0; 20]);
        for value in [count, 0, header_24, flags, header_2c] {
            expected.extend(u(value));
        }
    }
    expected.extend([0; 8]);
    assert_eq!(out, expected);
    assert_eq!(
        events,
        [
            Event::Reserve(0x10),
            fixup(0x14, (BSS, 0)),
            Event::Reserve(2 * 0x54 + 0x250),
            fixup(4, (BSS, 0x10)),
            fixup(0x40, (1, 16)),
            fixup(8, (1, 8)),
            fixup(0x30, (0, 0x54)),
            fixup(0x54, (1, 0)),
            fixup(0x5C, (1, 8)),
            fixup(0x64, (BSS, 0x700)),
            define("g", BSS, 0x700),
            fixup(0x68, (BSS, 0x720)),
            fixup(0x6C, (1, 16)),
            fixup(0x74, (0, 0xB4)),
            fixup(0xB4, (1, 24)),
            define("o", 0, 0),
        ]
    );
}

#[test]
fn an_object_without_statics_and_with_an_empty_name_list() {
    let mut object = module_object();
    object.storage = Some(ObjectStorage { public: BssSymbol { offset: 0, name: None }, statics: None });
    object.info = None;
    object.public_bytes = None;
    object.name = None;
    object.method_count = 0;
    object.method_names = Some(Vec::new());
    let table = ObjectTable { objects: vec![object], ..Default::default() };
    let (out, events) = emit(false, vec![record("o", Body::ObjectTable(table))]);
    assert_eq!(out.len(), 0x84);
    assert_eq!(
        events[4..],
        [fixup(0x30, (0, 0x54)), fixup(0x64, (BSS, 0)), Event::Unique((BSS, 0)), define("o", 0, 0)]
    );
}

#[test]
fn contradictory_descriptors_are_refused() {
    let check = |object: ObjectDescriptor, message: &str| {
        let table = ObjectTable { objects: vec![object], ..Default::default() };
        assert_eq!(emit_error(false, record("o", Body::ObjectTable(table))), format!("bad table record: {message}"));
    };
    check(ObjectDescriptor::default(), "object storage contradicts the descriptor flags");
    check(
        ObjectDescriptor { flags: 2, ..module_object() },
        "object storage contradicts the descriptor flags",
    );
    check(ObjectDescriptor { method_count: 3, ..module_object() }, "method count and method names differ");
}

fn info(object_table: Ref, modules: Vec<Word>) -> Record {
    record(
        "i",
        Body::ProjectInfo(ProjectInfo {
            object_table,
            header_08: [1; 8],
            modules,
            header_14: [2; 4],
            link_18: t(0),
            link_1c: t(1),
            header_20: [3; 8],
        }),
    )
}

fn emit_info(modules: Vec<Word>, object_table: Ref) -> Result<(Vec<u8>, Vec<Event>), String> {
    let mut sink = Recorder::default();
    let objects = (0..3).map(|_| ObjectDescriptor { flags: 2, ..Default::default() }).collect();
    let (mut arenas, first, _) = two_arenas(&mut sink, vec![info(object_table, modules)]);
    let section: SectionId = sink.existing();
    let table = record("o", Body::ObjectTable(ObjectTable { objects, ..Default::default() }));
    arenas.push(TypeArena { section, records: vec![table] });
    let out = Emitter::new(false).emit_arena(&mut sink, &arenas, first).map_err(|e| e.to_string())?;
    Ok((out, sink.events))
}

#[test]
fn project_information_bytes_and_module_pointers() {
    let table = to(ArenaId(2), 0, 0);
    // Word i of the module table is word i; its pointer comes from word 2 * i.
    let modules = vec![Word::Ref(to(TARGETS, 1, 0)), Word::Value(7), Word::Value(u32::MAX), Word::Value(0), Word::Ref(to(TARGETS, 3, 0))];
    let (out, events) = emit_info(modules, table).unwrap();
    let expected = [&[0; 8][..], &[1; 8], &[0; 4], &[2; 4], &[0; 8], &[3; 8]].concat();
    assert_eq!(out, expected);
    assert_eq!(
        events,
        [
            fixup(4, (2, 0)),
            fixup(0x18, (1, 0)),
            fixup(0x1C, (1, 8)),
            Event::Section(1),
            Event::Data(3, [u(0), u(7), u(u32::MAX)].concat()),
            Event::Fixup((3, 0), (1, 8), 0x12),
            Event::Fixup((3, 8), (1, 24), 0x12),
            fixup(0x10, (3, 0)),
            define("i", 0, 0),
        ]
    );
}

#[test]
fn project_information_errors() {
    let table = to(ArenaId(2), 0, 0);
    let bad = "bad table record: ";
    assert_eq!(emit_info(vec![], table).unwrap_err(), format!("{bad}module pointer words are missing"));
    let not_pointer = vec![Word::Value(0), Word::Value(1), Word::Value(5), Word::Value(0), Word::Value(0)];
    assert_eq!(emit_info(not_pointer, table).unwrap_err(), format!("{bad}a module word is not a pointer"));
    for wrong in [to(ArenaId(1), 0, 0), to(ArenaId(2), 0, 4)] {
        assert_eq!(
            emit_info(vec![], wrong).unwrap_err(),
            format!("{bad}project information must point at the object table")
        );
    }
}
