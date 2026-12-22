use super::*;
use crate::procedure::ReleaseTable;
use crate::RecordType;

fn list(kind: TemporaryKind, held: bool, offsets: &[i16]) -> TemporaryList {
    TemporaryList { kind, held, offsets: offsets.to_vec() }
}

fn entry(offset: i16, kind: SlotKind) -> Slot {
    Slot { offset, number: Some(0x0FFF), number_hidden: false, kind }
}

fn every_kind() -> Vec<TemporaryList> {
    use TemporaryKind::*;
    vec![
        list(Variant, false, &[-164, -180]),
        list(PlainVariant, false, &[-196]),
        list(Short, false, &[-198]),
        list(Long, false, &[-204]),
        list(Eight, false, &[-212]),
        list(Object, false, &[-216]),
        list(String, false, &[-220, -224]),
        list(String, true, &[-228]),
        list(Object, true, &[-232]),
        list(Variant, true, &[-248]),
        list(Long, true, &[-252]),
    ]
}

#[test]
fn strings_then_objects_then_variants_are_listed_and_the_rest_left_out() {
    let lists = every_kind();
    assert_eq!(
        temporaries(&lists, false),
        [
            entry(-220, SlotKind::Text),
            entry(-224, SlotKind::Text),
            entry(-216, SlotKind::Object),
            entry(-164, SlotKind::Variant),
            entry(-180, SlotKind::Variant),
        ]
    );
    assert_eq!(
        temporaries(&lists, true),
        [
            entry(-228, SlotKind::Text),
            entry(-232, SlotKind::Object),
            entry(-248, SlotKind::Variant),
        ]
    );
}

#[test]
fn a_temporary_has_no_member_number_in_either_form_of_an_entry() {
    let mut narrow = ReleaseTable::new();
    for slot in temporaries(&every_kind(), true) {
        narrow.push(&slot).unwrap();
    }
    let (data, links) = narrow.finish().unwrap();
    assert_eq!(
        data,
        [
            0x18, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0, 0x1C, 0xFF, 1, 0, 0x18, 0xFF, 3, 0, 0x08, 0xFF,
            2, 0,
        ]
    );
    assert!(links.is_empty());

    // After a record with converted members every entry is numbered.
    let record = SlotKind::Record(RecordType {
        layout: None,
        size: 4,
        owns_members: false,
        numbered_members: true,
        marked: false,
    });
    let mut wide = ReleaseTable::new();
    wide.push(&Slot { offset: -0x88, number: None, number_hidden: false, kind: record }).unwrap();
    wide.push(&temporaries(&every_kind(), true)[0]).unwrap();
    let (data, _) = wide.finish().unwrap();
    assert_eq!(data[0x0C + 0x1C..], [0x1C, 0xFF, 0x01, 0x20, 0, 0, 0xFF, 0x0F]);
}
