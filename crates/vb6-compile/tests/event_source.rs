use vb6_compile::event_source;
use vb6_image::{ArenaId, Ref};

fn at(record: usize) -> Ref {
    Ref { arena: ArenaId(record), record, offset: 0 }
}

/// The record's bytes for a source with `count` events.
fn bytes(count: [u8; 2]) -> [u8; 0x28] {
    [
        0x40, 0, count[0], count[1], // flags, event count
        0xFF, 0xFF, 0xFF, 0xFF, // 0x04
        0, 0, 0, 0, // identifier link
        0xFF, 0xFF, 0xFF, 0xFF, // 0x0C
        0, 0, 0, 0, // 0x10, 0x12
        0, 0, 0, 0, // 0x14
        0, 0, 0, 0, // handler table link
        0, 0, 0, 0, // 0x1C
        0, 0, 0, 0, // name link
        0xFF, 0xFF, 0xFF, 0xFF, // 0x24
    ]
}

#[test]
fn an_event_source_counts_its_events_and_keeps_their_handlers_in_order() {
    let mut handlers = vec![None; 31];
    handlers[0] = Some(at(3));
    handlers[30] = Some(at(4));
    let source = event_source(at(1), at(2), handlers.clone());

    assert_eq!(source.data, bytes([31, 0]));
    assert_eq!(source.guid, Some(at(1)));
    assert_eq!(source.table, Vec::<u8>::new());
    assert_eq!(source.name, Some(at(2)));
    assert_eq!(source.events, handlers);
}

#[test]
fn an_event_count_takes_both_bytes_of_its_field() {
    let source = event_source(at(1), at(2), vec![None; 0x0102]);

    assert_eq!(source.data, bytes([0x02, 0x01]));
    assert_eq!(source.events, vec![None; 0x0102]);
}

#[test]
fn an_event_source_without_events_has_no_handlers() {
    let source = event_source(at(1), at(2), Vec::new());

    assert_eq!(source.data, bytes([0, 0]));
    assert_eq!(source.events, vec![]);
}

#[test]
#[should_panic(expected = "an interface's events can be counted")]
fn more_events_than_the_record_counts_are_not_accepted() {
    event_source(at(1), at(2), vec![None; 0x1_0000]);
}
