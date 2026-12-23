//! The control record an object has for itself as a source of events.

use vb6_image::{Control, Ref};

/// The event source is a plain interface, not one derived from `IDispatch`.
const SOURCE_FLAGS: u16 = 0x40;
const NONE: u32 = u32::MAX;

/// The record of an object's own event source. `events` is the record holding the identifier of
/// the events interface, which is not derived from `IDispatch`, `name` the one holding the name of
/// the source, and `handlers` has one item for each event, in the interface's order, with the
/// procedure that handles it.
///
/// # Panics
///
/// If there are more events than the record can count.
pub fn event_source(events: Ref, name: Ref, handlers: Vec<Option<Ref>>) -> Control {
    let count = u16::try_from(handlers.len()).expect("an interface's events can be counted");
    let mut data = [0; 0x28];
    data[0x00..0x02].copy_from_slice(&SOURCE_FLAGS.to_le_bytes());
    data[0x02..0x04].copy_from_slice(&count.to_le_bytes());
    for at in [0x04, 0x0C, 0x24] {
        data[at..at + 4].copy_from_slice(&NONE.to_le_bytes());
    }
    Control { data, guid: Some(events), table: Vec::new(), name: Some(name), events: handlers }
}
