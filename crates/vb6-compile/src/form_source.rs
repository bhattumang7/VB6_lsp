//! The event source of a form: the form itself, raising the events of VB's `Form` class.

use vb6_image::{Control, Ref};

use crate::event_source;

/// The identifier of the events interface of VB's `Form` class.
pub const FORM_EVENTS: [u8; 16] = [
    0x3A, 0x4F, 0xAD, 0x33, 0x99, 0x66, 0xCF, 0x11, 0xB7, 0x0C, 0x00, 0xAA, 0x00, 0x60, 0xD3, 0x93,
];
/// The number of events of that interface.
const FORM_EVENT_COUNT: usize = 31;

/// The record of the event source of a form that handles none of its events. `events` is the
/// record holding [`FORM_EVENTS`] and `name` the one holding the name of the source.
pub fn form_event_source(events: Ref, name: Ref) -> Control {
    event_source(events, name, vec![None; FORM_EVENT_COUNT])
}
