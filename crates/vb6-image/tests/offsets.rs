//! Where pointers into the various record types lead.

mod common;

use common::*;
use vb6_image::*;

/// The section offset a pointer to `(record, offset)` of `records` resolves to.
fn resolve(native: bool, records: Vec<Record>, record_index: usize, offset: u32) -> Result<u32, String> {
    let mut sink = Recorder::default();
    let mut arenas = Arenas::default();
    let section = sink.existing();
    let pointer = to(ArenaId(1), record_index, offset);
    let body = Body::Type9 { data: vec![0; 12], links: [Some(pointer), None] };
    let first = arenas.push(TypeArena { section, records: vec![record("r", body)] });
    let section = sink.existing();
    arenas.push(TypeArena { section, records });
    Emitter::new(native).emit_arena(&mut sink, &arenas, first).map_err(|e| e.to_string())?;
    match &sink.events[0] {
        Event::Fixup(_, (1, offset), _) => Ok(*offset),
        other => panic!("unexpected {other:?}"),
    }
}

fn lead() -> Record {
    copy("lead", 8)
}

#[test]
fn plain_records() {
    let records = || vec![lead(), copy("a", 8)];
    assert_eq!(resolve(false, records(), 1, 0), Ok(8));
    assert_eq!(resolve(false, records(), 1, 5), Ok(13));
    // Outside every record: the length of the arena.
    assert_eq!(resolve(false, records(), 1, 8), Ok(16));
}

#[test]
fn types_11_and_12_are_reached_at_their_second_word() {
    let pair = |len| record("b", Body::Copy { kind: CopyKind::Type11, data: vec![0; len] });
    assert_eq!(resolve(false, vec![lead(), pair(8)], 1, 0), Ok(12));
    assert_eq!(resolve(false, vec![lead(), pair(4), copy("c", 8)], 1, 0), Ok(20));
}

#[test]
fn records_without_output_are_never_reached() {
    let skipped = || record("d", Body::Declare(Declare::Static { dll: None, function: "f".into() }));
    assert_eq!(resolve(false, vec![lead(), skipped(), copy("a", 8)], 2, 0), Ok(8));
    assert_eq!(resolve(false, vec![skipped(), lead()], 0, 0), Ok(8));
    let other = || record("u", Body::Unemitted { kind: 16, len: 8 });
    assert_eq!(resolve(false, vec![other(), copy("a", 8)], 1, 0), Ok(0));
}

#[test]
fn type_14_is_counted() {
    let counted = || record("u", Body::Unemitted { kind: 14, len: 8 });
    assert_eq!(resolve(false, vec![counted(), lead()], 1, 0), Ok(8));
    assert_eq!(resolve(false, vec![lead(), counted()], 1, 0), Ok(8));
    assert_eq!(
        resolve(false, vec![counted()], 0, 4),
        Err("bad table record: pointer into the middle of a type 14 record".into())
    );
}

#[test]
fn p_code_stubs_are_reached_past_their_prefix() {
    let proc = ProcCode { section: Recorder::default().existing(), code_len: 0 };
    let stubs = || {
        vec![
            record("p", Body::ProcStub { len: 16, proc }),
            record("m", Body::MethodStub { len: 24, proc, slot: 1 }),
            lead(),
        ]
    };
    assert_eq!(resolve(false, stubs(), 0, 2), Ok(0));
    assert_eq!(resolve(false, stubs(), 0, 5), Ok(3));
    assert_eq!(resolve(false, stubs(), 1, 4), Ok(12));
    assert_eq!(resolve(false, stubs(), 2, 0), Ok(32));
    // Inside the prefix nothing matches.
    assert_eq!(resolve(false, stubs(), 0, 1), Ok(40));
}

#[test]
fn compiled_stubs() {
    let proc = ProcCode { section: Recorder::default().existing(), code_len: 0 };
    let stubs = || {
        vec![
            record("p", Body::ProcStub { len: 16, proc }),
            record("m", Body::MethodStub { len: 24, proc, slot: 1 }),
            lead(),
        ]
    };
    assert_eq!(resolve(true, stubs(), 1, 4), Ok(0));
    assert_eq!(resolve(true, stubs(), 1, 11), Ok(8));
    assert_eq!(resolve(true, stubs(), 1, 22), Ok(19));
    assert_eq!(resolve(true, stubs(), 1, 23), Ok(21));
    assert_eq!(resolve(true, stubs(), 2, 0), Ok(13));
}

#[test]
fn a_parameter_list_counts_to_the_end_of_its_elements() {
    let mut data = vec![0; 0x30];
    data[0] = 1;
    let list = record(
        "p",
        Body::Parameters(Parameters {
            data,
            link_04: None,
            array: vec![None],
            link_14: None,
            link_18: None,
            element_links: Default::default(),
        }),
    );
    assert_eq!(resolve(false, vec![list, lead()], 1, 0), Ok(0x1F));
}

#[test]
fn private_object_records_count_their_data() {
    let object = PrivateObject {
        data: vec![0; 0x40],
        info: Ref { arena: ArenaId(0), record: 0, offset: 0 },
        link_2c: None,
        variables: vec![],
        methods: vec![],
        events: vec![],
        links_28: vec![],
    };
    let private = record("m", Body::PrivateObject(Box::new(object)));
    assert_eq!(resolve(false, vec![private, lead()], 1, 0), Ok(0x40));
}

#[test]
fn pointers_that_lead_nowhere_are_refused() {
    assert_eq!(resolve(false, vec![lead()], 1, 0), Err("bad table record: pointer to a missing record".into()));
}

#[test]
fn the_object_table_places_entries_and_name_lists() {
    let object = |names: usize| ObjectDescriptor {
        flags: 2,
        method_count: names as u32,
        method_names: Some(vec![None; names]),
        ..Default::default()
    };
    let table = || record("o", Body::ObjectTable(ObjectTable { objects: vec![object(2), object(1)], ..Default::default() }));
    // Header 0x54, two entries, then lists at 0xB4 and 0xBC; 0xC0 in all.
    assert_eq!(resolve(false, vec![lead(), table()], 1, 0), Ok(8));
    assert_eq!(resolve(false, vec![lead(), table()], 1, 0x84), Ok(0x8C));
    // A name list is placed as if the table opened the section.
    assert_eq!(resolve(false, vec![lead(), table()], 1, 0xBC), Ok(0xBC));
    assert_eq!(resolve(false, vec![lead(), table()], 1, 0xB8), Ok(0xC8));
    assert_eq!(resolve(false, vec![table(), lead()], 1, 0), Ok(0xC0));
}
