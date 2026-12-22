use vb6_compile::StringLiterals;
use vb6_image::{ArenaId, Arenas, Body, CopyKind, Record, Ref, TypeArena};
use vb6_object::SectionId;

fn arenas() -> (Arenas, ArenaId) {
    let mut arenas = Arenas::default();
    let first = Record { name: None, body: Body::Copy { kind: CopyKind::Type1, data: vec![7; 4] } };
    let arena = arenas.push(TypeArena { section: SectionId::UNINITIALIZED, records: vec![first] });
    (arenas, arena)
}

fn data(arenas: &Arenas, at: Ref) -> &[u8] {
    let record = &arenas.0[at.arena.0].records[at.record];
    assert_eq!(record.name, None);
    match &record.body {
        Body::Copy { kind: CopyKind::Type11, data } => data,
        other => panic!("not a literal record: {other:?}"),
    }
}

#[test]
fn a_literal_holds_its_byte_length_units_terminator_and_filling() {
    let (mut arenas, arena) = arenas();
    let mut literals = StringLiterals::new(arena);
    let cases: [(&str, &[u8]); 5] = [
        ("", &[0, 0, 0, 0, 0, 0, 0, 0]),
        ("A", &[2, 0, 0, 0, b'A', 0, 0, 0]),
        ("Hi", &[4, 0, 0, 0, b'H', 0, b'i', 0, 0, 0, 0, 0]),
        ("\u{e9}\u{20ac}\u{1F600}", &[8, 0, 0, 0, 0xE9, 0, 0xAC, 0x20, 0x3D, 0xD8, 0x00, 0xDE, 0, 0, 0, 0]),
        ("a\0b", &[6, 0, 0, 0, b'a', 0, 0, 0, b'b', 0, 0, 0]),
    ];
    for (index, (value, expected)) in cases.into_iter().enumerate() {
        let at = literals.intern(&mut arenas, value);
        assert_eq!(at, Ref { arena, record: index + 1, offset: 0 }, "{value:?}");
        assert_eq!(data(&arenas, at), expected, "{value:?}");
    }
}

#[test]
fn identical_literals_share_a_record_and_case_separates_them() {
    let (mut arenas, arena) = arenas();
    let mut literals = StringLiterals::new(arena);
    let records: Vec<usize> = ["x", "X", "x", "", "X", ""]
        .into_iter()
        .map(|value| literals.intern(&mut arenas, value).record)
        .collect();
    assert_eq!(records, [1, 2, 1, 3, 2, 3]);
    assert_eq!(arenas.0[arena.0].records.len(), 4);
}
