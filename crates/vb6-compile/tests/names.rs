use vb6_compile::NameRecords;
use vb6_image::{ArenaId, Arenas, Body, CopyKind, Ref, TypeArena};
use vb6_object::SectionId;

fn arenas() -> Arenas {
    Arenas(vec![TypeArena { section: SectionId::UNINITIALIZED, records: Vec::new() }])
}

fn at(record: usize) -> Ref {
    Ref { arena: ArenaId(0), record, offset: 0 }
}

fn data(arenas: &Arenas, record: usize) -> &[u8] {
    let record = &arenas.0[0].records[record];
    assert_eq!(record.name, None);
    match &record.body {
        Body::Copy { kind: CopyKind::Type2, data } => data,
        other => panic!("not a name record: {other:?}"),
    }
}

#[test]
fn a_name_is_terminated_and_filled_to_four_bytes() {
    let mut arenas = arenas();
    let mut names = NameRecords::new(ArenaId(0));
    assert_eq!(names.intern(&mut arenas, b"Module1"), at(0));
    assert_eq!(names.intern(&mut arenas, b"abc"), at(1));
    assert_eq!(names.intern(&mut arenas, b""), at(2));
    assert_eq!(data(&arenas, 0), b"Module1\0");
    assert_eq!(data(&arenas, 1), b"abc\0");
    assert_eq!(data(&arenas, 2), [0; 4]);
}

#[test]
fn only_identical_names_are_shared() {
    let mut arenas = arenas();
    let mut names = NameRecords::new(ArenaId(0));
    assert_eq!(names.intern(&mut arenas, b"Form"), at(0));
    assert_eq!(names.intern(&mut arenas, b"form"), at(1));
    assert_eq!(names.intern(&mut arenas, b"Form"), at(0));
    assert_eq!(names.intern(&mut arenas, b"Form\0tail"), at(0));
    assert_eq!(arenas.0[0].records.len(), 2);
    assert_eq!(data(&arenas, 1), b"form\0\0\0\0");
}
