use std::collections::BTreeMap;

use vb6_compile::{ModuleDataRecords, RecordType, Slot, SlotKind};
use vb6_image::{ArenaId, Arenas, Body, Ref, TypeArena};
use vb6_object::SectionId;

fn arenas() -> Arenas {
    Arenas(vec![TypeArena { section: SectionId::UNINITIALIZED, records: Vec::new() }])
}

fn at(record: usize) -> Ref {
    Ref { arena: ArenaId(0), record, offset: 0 }
}

fn slot(offset: i16, kind: SlotKind) -> Slot {
    Slot { offset, number: None, number_hidden: false, kind }
}

fn table(arenas: &Arenas, record: usize) -> (&[u8], &BTreeMap<u32, Ref>) {
    let record = &arenas.0[0].records[record];
    assert_eq!(record.name, None);
    match &record.body {
        Body::TypeTable(table) => (&table.data, &table.links),
        other => panic!("not a table: {other:?}"),
    }
}

#[test]
fn a_module_without_anything_to_release_has_only_the_header() {
    let mut arenas = arenas();
    let mut records = ModuleDataRecords::new(ArenaId(0));
    let variables = [slot(0, SlotKind::Plain)];
    assert_eq!(records.intern(&mut arenas, 2, &variables), Ok(at(0)));
    let (data, links) = table(&arenas, 0);
    assert_eq!(data, [0x0C, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
    assert!(links.is_empty());
}

#[test]
fn released_variables_are_listed_by_data_offset() {
    let mut arenas = arenas();
    let mut records = ModuleDataRecords::new(ArenaId(0));
    let variables = [slot(4, SlotKind::Text), slot(0, SlotKind::Plain), slot(8, SlotKind::Object)];
    assert_eq!(records.intern(&mut arenas, 0x0C, &variables), Ok(at(0)));
    let (data, links) = table(&arenas, 0);
    assert_eq!(data, [0x14, 0, 0x0C, 0, 0, 0, 2, 0, 0, 0, 0, 0, 4, 0, 1, 0, 8, 0, 3, 0]);
    assert!(links.is_empty());
}

#[test]
fn a_record_variable_points_at_its_layout() {
    let mut arenas = arenas();
    let mut records = ModuleDataRecords::new(ArenaId(0));
    let layout = Ref { arena: ArenaId(0), record: 7, offset: 4 };
    let record = SlotKind::Record(RecordType {
        layout: Some(layout),
        size: 4,
        owns_members: true,
        numbered_members: false,
        marked: false,
    });
    assert_eq!(records.intern(&mut arenas, 0x10, &[slot(0, record)]), Ok(at(0)));
    let (data, links) = table(&arenas, 0);
    let mut expected = vec![0x28, 0, 0x10, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0x29, 0];
    expected.resize(0x28, 0);
    assert_eq!(data, expected);
    assert_eq!(links, &BTreeMap::from([(0x14, layout)]));
}

#[test]
fn equal_descriptions_are_shared() {
    let mut arenas = arenas();
    let mut records = ModuleDataRecords::new(ArenaId(0));
    assert_eq!(records.intern(&mut arenas, 0, &[]), Ok(at(0)));
    assert_eq!(records.intern(&mut arenas, 4, &[]), Ok(at(1)));
    assert_eq!(records.intern(&mut arenas, 4, &[slot(0, SlotKind::Text)]), Ok(at(2)));
    assert_eq!(records.intern(&mut arenas, 0, &[slot(0, SlotKind::Plain)]), Ok(at(0)));
    assert_eq!(arenas.0[0].records.len(), 3);
}
