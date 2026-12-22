use vb6_codegen::module_data::{DataItem, DataKind, LayoutError};
use vb6_compile::{instance_layout, InstanceLayout};

fn private(kind: DataKind) -> DataItem {
    DataItem { kind, is_public: false }
}

fn public(kind: DataKind) -> DataItem {
    DataItem { kind, is_public: true }
}

fn layout(placements: &[(usize, u16)], size: u16) -> InstanceLayout {
    InstanceLayout { placements: placements.to_vec(), size, alignment: 4 }
}

#[test]
fn an_instance_without_variables_is_its_header_and_closing_slots() {
    assert_eq!(instance_layout(&[]), Ok(layout(&[], 0x3C)));
}

#[test]
fn variables_follow_the_header_each_on_its_alignment() {
    let items = [
        private(DataKind::Byte),
        private(DataKind::Integer),
        private(DataKind::Byte),
        private(DataKind::Double),
        private(DataKind::Variant),
        private(DataKind::Object),
        private(DataKind::FixedString(3)),
        private(DataKind::Byte),
    ];
    let places = [
        (0, 0x34),
        (1, 0x36),
        (2, 0x38),
        (3, 0x3C),
        (4, 0x44),
        (5, 0x54),
        (6, 0x58),
        (7, 0x5E),
    ];
    // The last variable ends at 0x5F; the closing slots start at 0x60.
    assert_eq!(instance_layout(&items), Ok(layout(&places, 0x68)));
}

#[test]
fn public_variables_come_first_each_group_in_declaration_order() {
    let items = [
        private(DataKind::Byte),
        public(DataKind::Long),
        private(DataKind::String),
        public(DataKind::Integer),
    ];
    let places = [(1, 0x34), (3, 0x38), (0, 0x3A), (2, 0x3C)];
    assert_eq!(instance_layout(&items), Ok(layout(&places, 0x48)));
}

#[test]
fn a_fixed_array_is_addressed_past_the_data_ahead_of_its_descriptor() {
    let longs = DataKind::FixedArray { element: Box::new(DataKind::Long), dimensions: 1 };
    let objects = DataKind::FixedArray { element: Box::new(DataKind::Object), dimensions: 2 };
    let items = [private(longs), private(objects)];
    // 4 + 0x18 bytes, then 16 + 0x20.
    assert_eq!(instance_layout(&items), Ok(layout(&[(0, 0x38), (1, 0x60)], 0x88)));
}

#[test]
fn an_instance_takes_at_most_0xffe8_bytes() {
    let most = [private(DataKind::FixedString(0x7FD6))];
    assert_eq!(instance_layout(&most), Ok(layout(&[(0, 0x34)], 0xFFE8)));

    let more = [private(DataKind::FixedString(0x7FD7))];
    assert_eq!(instance_layout(&more), Err(LayoutError::TooLarge));

    // The variables alone pass the limit.
    let block = [private(DataKind::FixedString(0x7FF5))];
    assert_eq!(instance_layout(&block), Err(LayoutError::TooLarge));
}

#[test]
fn a_record_without_members_has_no_place() {
    let empty = [private(DataKind::Record(Vec::new()))];
    assert_eq!(instance_layout(&empty), Err(LayoutError::Empty));
}
