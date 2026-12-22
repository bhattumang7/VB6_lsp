use super::*;

fn footprint(size: u32, alignment: u16, bias: u16) -> Footprint {
    Footprint { size, alignment, bias }
}

fn item(kind: DataKind) -> DataItem {
    DataItem { kind, with_events: false }
}

fn layout(kinds: &[DataKind]) -> DataLayout {
    let items: Vec<DataItem> = kinds.iter().cloned().map(item).collect();
    layout_module_data(&items).unwrap()
}

#[test]
fn every_scalar_kind_has_its_size_and_capped_alignment() {
    let cases = [
        (DataKind::Byte, footprint(1, 1, 0)),
        (DataKind::Boolean, footprint(2, 2, 0)),
        (DataKind::Integer, footprint(2, 2, 0)),
        (DataKind::Long, footprint(4, 4, 0)),
        (DataKind::Single, footprint(4, 4, 0)),
        (DataKind::Double, footprint(8, 4, 0)),
        (DataKind::Currency, footprint(8, 4, 0)),
        (DataKind::Date, footprint(8, 4, 0)),
        (DataKind::Decimal, footprint(16, 4, 0)),
        (DataKind::String, footprint(4, 4, 0)),
        (DataKind::Variant, footprint(16, 4, 0)),
        (DataKind::Object, footprint(4, 4, 0)),
        (DataKind::DynamicArray, footprint(4, 4, 0)),
        (DataKind::FixedString(5), footprint(10, 1, 0)),
    ];
    for (kind, expected) in cases {
        assert_eq!(kind.footprint(), Ok(expected), "{kind:?}");
    }
}

#[test]
fn a_fixed_array_variable_holds_a_descriptor_with_data_ahead_of_it() {
    let array = |element: DataKind, dimensions| DataKind::FixedArray {
        element: Box::new(element),
        dimensions,
    };
    assert_eq!(array(DataKind::Long, 1).footprint(), Ok(footprint(28, 4, 4)));
    assert_eq!(array(DataKind::String, 3).footprint(), Ok(footprint(44, 4, 4)));
    assert_eq!(array(DataKind::Variant, 1).footprint(), Ok(footprint(28, 4, 4)));
    assert_eq!(array(DataKind::Object, 1).footprint(), Ok(footprint(40, 4, 16)));
    assert_eq!(array(DataKind::Object, 2).footprint(), Ok(footprint(48, 4, 16)));
    assert_eq!(
        array(DataKind::Record(vec![DataKind::Long]), 1).footprint(),
        Ok(footprint(28, 4, 4))
    );
    assert_eq!(array(DataKind::FixedString(0), 1).footprint(), Err(LayoutError::Empty));
}

#[test]
fn an_in_place_array_strides_over_aligned_elements() {
    let array = |element: DataKind, elements| DataKind::InlineArray {
        element: Box::new(element),
        elements,
    };
    assert_eq!(array(DataKind::Integer, 3).footprint(), Ok(footprint(6, 2, 0)));
    assert_eq!(array(DataKind::Double, 2).footprint(), Ok(footprint(16, 4, 0)));
    assert_eq!(array(DataKind::FixedString(3), 2).footprint(), Ok(footprint(12, 1, 0)));
    assert_eq!(array(DataKind::Long, 0x3FFA).footprint(), Ok(footprint(0xFFE8, 4, 0)));
    assert_eq!(array(DataKind::Long, 0x3FFB).footprint(), Err(LayoutError::TooLarge));
    assert_eq!(array(DataKind::Long, u32::MAX).footprint(), Err(LayoutError::TooLarge));
    assert_eq!(array(DataKind::FixedString(0), 1).footprint(), Err(LayoutError::Empty));
}

#[test]
fn a_record_aligns_members_and_pads_to_its_own_alignment() {
    let record = |members: &[DataKind]| DataKind::Record(members.to_vec()).footprint();
    assert_eq!(record(&[DataKind::Byte, DataKind::Long]), Ok(footprint(8, 4, 0)));
    assert_eq!(record(&[DataKind::Long, DataKind::Byte]), Ok(footprint(8, 4, 0)));
    assert_eq!(record(&[DataKind::Byte, DataKind::Byte]), Ok(footprint(2, 1, 0)));
    assert_eq!(record(&[DataKind::Integer, DataKind::Byte]), Ok(footprint(4, 2, 0)));
    assert_eq!(record(&[DataKind::Byte, DataKind::Double]), Ok(footprint(12, 4, 0)));
    assert_eq!(record(&[DataKind::Byte, DataKind::FixedString(2)]), Ok(footprint(5, 1, 0)));
    assert_eq!(
        record(&[DataKind::Byte, DataKind::Record(vec![DataKind::Integer]), DataKind::Byte]),
        Ok(footprint(6, 2, 0))
    );
    assert_eq!(record(&[]), Err(LayoutError::Empty));
    assert_eq!(record(&[DataKind::FixedString(0)]), Err(LayoutError::Empty));
    assert_eq!(
        record(&[DataKind::FixedString(0x7FF4), DataKind::Byte]),
        Err(LayoutError::TooLarge)
    );
}

#[test]
fn variables_start_on_their_alignment_and_a_reserved_slot_closes_the_block() {
    let out = layout(&[
        DataKind::Integer,
        DataKind::Long,
        DataKind::Byte,
        DataKind::Double,
        DataKind::Byte,
        DataKind::FixedString(1),
        DataKind::Integer,
    ]);
    assert_eq!(
        out,
        DataLayout {
            placements: vec![(0, 0), (1, 4), (2, 8), (3, 12), (4, 20), (5, 21), (6, 24)],
            size: 32,
        }
    );
}

#[test]
fn a_fixed_array_is_addressed_past_its_leading_data() {
    let out = layout(&[
        DataKind::Integer,
        DataKind::FixedArray { element: Box::new(DataKind::Long), dimensions: 1 },
        DataKind::FixedArray { element: Box::new(DataKind::Object), dimensions: 1 },
    ]);
    assert_eq!(out, DataLayout { placements: vec![(0, 0), (1, 8), (2, 48)], size: 76 });
}

#[test]
fn a_block_without_variables_has_two_bytes_and_the_reserved_slot() {
    assert_eq!(layout(&[]), DataLayout { placements: vec![], size: 8 });
    assert_eq!(layout(&[DataKind::Byte]), DataLayout { placements: vec![(0, 0)], size: 8 });
}

#[test]
fn with_events_variables_are_placed_first() {
    let items = [
        item(DataKind::Integer),
        DataItem { kind: DataKind::Object, with_events: true },
        item(DataKind::Long),
        DataItem { kind: DataKind::Object, with_events: true },
    ];
    assert_eq!(
        layout_module_data(&items),
        Ok(DataLayout { placements: vec![(1, 0), (3, 4), (0, 8), (2, 12)], size: 20 })
    );
}

#[test]
fn the_block_limit_covers_the_reserved_slot() {
    let fits = [item(DataKind::FixedString(0x7FF2))];
    assert_eq!(
        layout_module_data(&fits),
        Ok(DataLayout { placements: vec![(0, 0)], size: 0xFFE8 })
    );
    let over = [item(DataKind::FixedString(0x7FF3))];
    assert_eq!(layout_module_data(&over), Err(LayoutError::TooLarge));
}

#[test]
fn a_static_block_has_no_reserved_slot() {
    let mut block = DataBlock::default();
    assert_eq!(block.size(), 0);
    assert_eq!(block.place(&DataKind::Byte), Ok(0));
    assert_eq!(block.place(&DataKind::Long), Ok(4));
    assert_eq!(block.place(&DataKind::Integer), Ok(8));
    assert_eq!(block.size(), 10);
}
