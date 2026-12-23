use vb6_compile::{form_event_source, FORM_EVENTS};
use vb6_image::{ArenaId, Ref};

fn at(record: usize) -> Ref {
    Ref { arena: ArenaId(record), record, offset: 0 }
}

#[test]
fn the_events_identifier_is_that_of_the_form_events_interface() {
    // {33AD4F3A-6699-11CF-B70C-00AA0060D393} as it is stored.
    assert_eq!(
        FORM_EVENTS,
        [
            0x3A, 0x4F, 0xAD, 0x33, 0x99, 0x66, 0xCF, 0x11, 0xB7, 0x0C, 0x00, 0xAA, 0x00, 0x60,
            0xD3, 0x93
        ]
    );
}

#[test]
fn a_form_without_handlers_has_an_empty_handler_for_each_of_its_events() {
    let source = form_event_source(at(1), at(2));

    assert_eq!(
        source.data,
        [
            0x40, 0, 31, 0, // flags, event count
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
    );
    assert_eq!(source.guid, Some(at(1)));
    assert_eq!(source.table, Vec::<u8>::new());
    assert_eq!(source.name, Some(at(2)));
    assert_eq!(source.events, vec![None; 31]);
}
