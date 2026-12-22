use std::collections::BTreeMap;

use vb6_compile::{
    ArrayType, LineNumber, Procedure, ProcedureError, RecordType, Slot, SlotKind,
};
use vb6_image::{ArenaId, Ref};

const OBJECT_INFO: Ref = Ref { arena: ArenaId(1), record: 2, offset: 0 };

fn to(record: usize) -> Ref {
    Ref { arena: ArenaId(3), record, offset: 0 }
}

fn words(values: &[u16]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

fn slot(offset: i16, kind: SlotKind) -> Slot {
    Slot { offset, number: None, number_hidden: false, kind }
}

const EMPTY_TABLE: [u16; 6] = [0x0C, 0, 0, 0, 0, 0];

/// The content of the first table of a procedure with no code.
fn first_table(procedure: Procedure) -> (Vec<u8>, BTreeMap<u32, Ref>) {
    let built = procedure.assemble(OBJECT_INFO).unwrap();
    assert_eq!(built.descriptor, 0);
    let length = usize::from(u16::from_le_bytes([built.data[0x18], built.data[0x19]]));
    let mut links = built.links.clone();
    assert_eq!(links.remove(&0), Some(OBJECT_INFO));
    (built.data[0x18..0x18 + length].to_vec(), links.into_iter().map(|(k, v)| (k - 0x18, v)).collect())
}

fn locals(slots: Vec<Slot>) -> (Vec<u8>, BTreeMap<u32, Ref>) {
    first_table(Procedure { locals: slots, ..Procedure::default() })
}

#[test]
fn a_procedure_without_variables_has_two_empty_tables() {
    let procedure = Procedure { code: vec![1, 2, 3], ..Procedure::default() };
    let built = procedure.assemble(OBJECT_INFO).unwrap();
    let mut expected = vec![1, 2, 3, 0];
    expected.extend(words(&[0, 0, 4, 0, 4, 0x24, 0, 0, 0, 0, 0, 0]));
    expected.extend(words(&EMPTY_TABLE));
    expected.extend(words(&EMPTY_TABLE));
    assert_eq!(built.data, expected);
    assert_eq!(built.descriptor, 4);
    assert_eq!(built.links, BTreeMap::from([(4, OBJECT_INFO)]));
}

#[test]
fn the_header_holds_the_sizes_and_flags() {
    let procedure = Procedure {
        code: vec![9; 8],
        parameters_end: 0x14,
        frame_low: -0x8C,
        flags: 0x16,
        ..Procedure::default()
    };
    let built = procedure.assemble(OBJECT_INFO).unwrap();
    assert_eq!(built.descriptor, 8);
    assert_eq!(built.data[8..0x20], words(&[0, 0, 12, 8, 8, 0x24, 0x16, 0, 0, 0, 0, 0]));
}

#[test]
fn strings_variants_and_objects_are_listed_and_plain_variables_are_not() {
    let (table, links) = locals(vec![
        slot(-0x88, SlotKind::Plain),
        slot(-0x8C, SlotKind::Text),
        slot(-0x9C, SlotKind::Variant),
        slot(-0xA0, SlotKind::Object),
    ]);
    assert_eq!(
        table,
        words(&[0x18, 0, 0, 3, 0, 0, 0xFF74, 1, 0xFF64, 2, 0xFF60, 3])
    );
    assert!(links.is_empty());
}

#[test]
fn a_member_number_is_stored_unless_the_symbol_hides_it() {
    let numbered = |number, number_hidden| Slot { offset: -0x88, number, number_hidden, kind: SlotKind::Text };
    let (table, _) = locals(vec![
        numbered(Some(4), false),
        numbered(Some(4), true),
        numbered(Some(0x0FFF), false),
    ]);
    assert_eq!(
        table,
        words(&[0x1A, 0, 0, 3, 0, 0, 0xFF78, 0x401, 5, 0xFF78, 1, 0xFF78, 1])
    );
}

#[test]
fn a_fixed_length_string_records_its_length_and_is_initialised() {
    let (table, _) = locals(vec![slot(-0xA0, SlotKind::FixedText { length: 7 })]);
    assert_eq!(table, words(&[0x16, 0, 1, 1, 0, 0, 0xFF60, 4, 0, 0, 7]));
}

fn record(owns_members: bool, numbered_members: bool, marked: bool) -> SlotKind {
    SlotKind::Record(RecordType {
        layout: Some(to(5)),
        size: 4,
        owns_members,
        numbered_members,
        marked,
    })
}

#[test]
fn a_record_is_listed_only_when_its_layout_says_so() {
    let (table, links) = locals(vec![slot(-0xA0, record(false, false, true))]);
    assert_eq!(table, words(&EMPTY_TABLE));
    assert!(links.is_empty());

    let (table, links) = locals(vec![slot(-0xA0, record(true, false, true))]);
    let mut expected = words(&[0x28, 0, 0, 1, 0, 0, 0xFF60, 0x29]);
    expected.resize(0x28, 0);
    assert_eq!(table, expected);
    assert_eq!(links, BTreeMap::from([(0x14, to(5))]));
}

#[test]
fn numbered_members_widen_every_later_entry() {
    let text = Slot { number: Some(2), ..slot(-0xA4, SlotKind::Text) };
    let (table, links) = locals(vec![
        slot(-0xC0, record(false, true, true)),
        text,
        slot(-0xA8, SlotKind::Object),
        slot(-0xE0, record(false, false, false)),
    ]);
    let mut expected = words(&[0x54, 0, 0, 4, 0, 0]);
    expected.extend(words(&[0xFF40, 0x3049, 0, 0xFFFF]));
    expected.resize(0x0C + 0x1C, 0);
    expected.extend(words(&[0xFF5C, 0x2401, 3, 2]));
    expected.extend(words(&[0xFF58, 0x2003, 0, 0xFFFF]));
    expected.extend(words(&[0xFF20, 0x2009, 0, 0xFFFF]));
    expected.resize(0x54, 0);
    assert_eq!(table, expected);
    assert_eq!(links, BTreeMap::from([(0x14, to(5))]));
}

/// A bounds header with the given dimension count and flag byte, every other byte `fill`.
fn bounds(dimensions: u16, flags: u8, fill: u8) -> Vec<u8> {
    let mut header = vec![fill; 0x18 + 8 * usize::from(dimensions.saturating_sub(1))];
    header[..2].copy_from_slice(&dimensions.to_le_bytes());
    header[2] = flags;
    header
}

fn array(element: SlotKind, header: Vec<u8>) -> ArrayType {
    ArrayType {
        in_frame: false,
        no_header: false,
        opaque: false,
        element,
        element_code: 0x48,
        header,
        header_target: None,
    }
}

fn one_array(array: ArrayType) -> (Vec<u8>, BTreeMap<u32, Ref>) {
    locals(vec![slot(-0xA0, SlotKind::Array(Box::new(array)))])
}

/// The expected table holding one initialised array entry of `length` bytes.
fn array_table(length: usize, flags: u16, element: u16, header: &[u8], at: usize) -> Vec<u8> {
    let mut table = words(&[0x0C + length as u16, 0, 1, 1, 0, 0, 0xFF60, flags, 0, 0, element]);
    table.resize(0x0C + length, 0);
    table[0x0C + at..0x0C + at + header.len()].copy_from_slice(header);
    table
}

#[test]
fn an_array_entry_copies_its_bounds_header() {
    let header = bounds(1, 0, 0x11);
    let (table, links) = one_array(array(SlotKind::Plain, header.clone()));
    assert_eq!(table, array_table(0x28, 5, 0, &header, 0x10));
    assert!(links.is_empty());

    let header = bounds(3, 0, 0x22);
    let (table, _) = one_array(array(SlotKind::Text, header.clone()));
    assert_eq!(table, array_table(0x38, 5, 1, &header, 0x10));
}

#[test]
fn an_in_frame_array_needs_an_entry_only_for_elements_to_release() {
    let in_frame = |element| ArrayType { in_frame: true, ..array(element, bounds(1, 0, 0)) };
    let (table, _) = one_array(in_frame(SlotKind::Plain));
    assert_eq!(table, words(&EMPTY_TABLE));
    let (table, _) = one_array(in_frame(SlotKind::FixedText { length: 3 }));
    assert_eq!(table, words(&EMPTY_TABLE));
    let (table, _) = one_array(in_frame(record(false, false, false)));
    assert_eq!(table, words(&EMPTY_TABLE));

    let mut expected = array_table(0x28, 0x85, 2, &bounds(1, 0, 0), 0x10);
    expected[4] = 0;
    let (table, _) = one_array(in_frame(SlotKind::Variant));
    assert_eq!(table, expected);

    let opaque = ArrayType { opaque: true, ..in_frame(SlotKind::Text) };
    let (table, _) = one_array(opaque);
    assert_eq!(table, array_table(0x28, 0x285, 0, &bounds(1, 0, 0), 0x10));
}

#[test]
fn an_array_without_a_header_takes_the_short_entry() {
    let kind = ArrayType { no_header: true, ..array(SlotKind::Text, Vec::new()) };
    let (table, links) = one_array(kind);
    assert_eq!(table, words(&[0x16, 0, 0, 1, 0, 0, 0xFF60, 0x105, 0, 0, 1]));
    assert!(links.is_empty());
}

#[test]
fn records_without_a_header_take_the_long_entry_and_link_their_layout() {
    let element = record(true, false, false);
    let kind = ArrayType { no_header: true, ..array(element, Vec::new()) };
    let (table, links) = one_array(kind);
    let mut expected = words(&[0x2C, 0, 0, 1, 0, 0, 0xFF60, 0x105, 0, 0, 0x29]);
    expected.resize(0x2C, 0);
    assert_eq!(table, expected);
    assert_eq!(links, BTreeMap::from([(0x0C + 0x0C, to(5))]));
}

#[test]
fn record_elements_link_their_layout_and_move_the_header() {
    let header = bounds(2, 0x20, 0);
    let kind = ArrayType { header_target: Some(to(9)), ..array(record(true, false, false), header.clone()) };
    let (table, links) = one_array(kind);
    // 8 for the second dimension, 4 for the flag byte, 0x38 for the wide form.
    assert_eq!(table, array_table(0x44, 5, 0x29, &header, 0x20));
    assert_eq!(links, BTreeMap::from([(0x0C + 0x0C, to(5)), (0x0C + 0x40, to(9))]));
}

#[test]
fn the_header_flag_byte_selects_what_follows_the_header() {
    let header = bounds(1, 0x40, 0);
    let kind = ArrayType { header_target: Some(to(9)), ..array(SlotKind::Object, header.clone()) };
    let (table, links) = one_array(kind);
    assert_eq!(table, array_table(0x2C, 5, 3, &header, 0x10));
    assert_eq!(links, BTreeMap::from([(0x0C + 0x28, to(9))]));

    let header = bounds(1, 0x20, 0);
    let kind = ArrayType { header_target: Some(to(9)), ..array(SlotKind::Plain, header.clone()) };
    let (table, links) = one_array(kind);
    assert_eq!(table, array_table(0x2C, 5, 0, &header, 0x10));
    assert_eq!(links, BTreeMap::from([(0x0C + 0x28, to(9))]));

    let header = bounds(1, 0x80, 0);
    let (table, links) = one_array(array(SlotKind::Plain, header.clone()));
    let mut expected = array_table(0x2C, 5, 0, &header, 0x10);
    expected[0x0C + 0x28] = 0x08;
    assert_eq!(table, expected);
    assert!(links.is_empty());
}

#[test]
fn a_bad_bounds_header_is_refused() {
    let assemble = |kind: ArrayType| {
        Procedure { locals: vec![slot(-0xA0, SlotKind::Array(Box::new(kind)))], ..Procedure::default() }
            .assemble(OBJECT_INFO)
            .unwrap_err()
    };
    for header in [Vec::new(), vec![1], bounds(1, 0, 0)[..0x17].to_vec()] {
        assert_eq!(assemble(array(SlotKind::Text, header)), ProcedureError::BoundsHeader);
    }
    for flags in [0x20, 0x40] {
        let kind = array(SlotKind::Text, bounds(1, flags, 0));
        assert_eq!(assemble(kind), ProcedureError::MissingHeaderTarget);
    }
}

#[test]
fn the_result_comes_first_then_temporaries_then_locals() {
    let (table, _) = first_table(Procedure {
        result: Some(slot(-0x88, SlotKind::Text)),
        temporaries_by_offset: vec![-0x8C, -0x90],
        temporaries: vec![slot(-0x94, SlotKind::Variant)],
        locals: vec![slot(-0x98, SlotKind::Object)],
        ..Procedure::default()
    });
    assert_eq!(
        table,
        words(&[0x20, 0, 0, 5, 0, 0x100, 0xFF78, 1, 0xFF74, 6, 0xFF70, 6, 0xFF6C, 2, 0xFF68, 3])
    );
}

#[test]
fn a_result_that_needs_no_release_leaves_the_table_unmarked() {
    let (table, _) = first_table(Procedure {
        result: Some(slot(-0x88, SlotKind::Plain)),
        ..Procedure::default()
    });
    assert_eq!(table, words(&EMPTY_TABLE));
}

#[test]
fn statement_temporaries_fill_the_second_table_on_a_four_byte_boundary() {
    let procedure = Procedure {
        locals: vec![slot(-0xA0, SlotKind::FixedText { length: 2 })],
        statement_temporaries_by_offset: vec![-0xA4],
        statement_temporaries: vec![slot(-0xA8, SlotKind::Text)],
        ..Procedure::default()
    };
    let built = procedure.assemble(OBJECT_INFO).unwrap();
    // The first table is 0x16 bytes, so two filling bytes precede the second.
    assert_eq!(built.data[0x0A..0x0C], words(&[0x30]));
    assert_eq!(built.data[0x2E..0x30], [0, 0]);
    assert_eq!(built.data[0x30..], words(&[0x14, 0, 0, 2, 0, 0, 0xFF5C, 6, 0xFF58, 1]));
}

#[test]
fn line_numbers_are_sorted_by_offset_and_precede_the_wide_operands() {
    let line = |code_offset, line| LineNumber { code_offset, line };
    let procedure = Procedure {
        line_numbers: vec![line(8, 30), line(2, 10), line(4, 20)],
        wide_operands: vec![0x100, 0x200],
        ..Procedure::default()
    };
    let built = procedure.assemble(OBJECT_INFO).unwrap();
    assert_eq!(built.data[0x0E..0x12], words(&[0x30, 0x3E]));
    assert_eq!(built.data[0x30..], words(&[3, 2, 10, 4, 20, 8, 30, 2, 0x100, 0x200]));

    let procedure = Procedure { wide_operands: vec![0x1234], ..Procedure::default() };
    let built = procedure.assemble(OBJECT_INFO).unwrap();
    assert_eq!(built.data[0x0E..0x12], words(&[0, 0x30]));
    assert_eq!(built.data[0x30..], words(&[1, 0x1234]));
}

fn sorted_lines(offsets: &[u16]) -> Vec<(u16, u16)> {
    let line_numbers =
        offsets.iter().zip(1..).map(|(&code_offset, line)| LineNumber { code_offset, line }).collect();
    let built = Procedure { line_numbers, ..Procedure::default() }.assemble(OBJECT_INFO).unwrap();
    built.data[0x32..]
        .chunks(4)
        .map(|c| (u16::from_le_bytes([c[0], c[1]]), u16::from_le_bytes([c[2], c[3]])))
        .collect()
}

#[test]
fn equal_offsets_keep_the_order_the_sort_leaves() {
    // Up to eight entries the last of the largest is moved to the end by exchange.
    assert_eq!(sorted_lines(&[4, 4]), [(4, 2), (4, 1)]);
    // Above eight, equal entries only see the middle one exchanged with the first.
    let same = sorted_lines(&[6; 9]);
    assert_eq!(same.iter().map(|&(_, l)| l).collect::<Vec<_>>(), [5, 2, 3, 4, 1, 6, 7, 8, 9]);
    let reversed = sorted_lines(&[9, 8, 7, 6, 5, 4, 3, 2, 1, 0]);
    assert_eq!(reversed, (0..10).map(|o| (o, 10 - o)).collect::<Vec<_>>());
}

#[test]
fn a_procedure_beyond_sixteen_bit_offsets_is_refused() {
    let procedure = Procedure { code: vec![0; 0xFFD0], ..Procedure::default() };
    assert_eq!(procedure.assemble(OBJECT_INFO).unwrap_err(), ProcedureError::TooLarge);
    let procedure = Procedure { code: vec![0; 0xFFCC], ..Procedure::default() };
    assert_eq!(procedure.assemble(OBJECT_INFO).unwrap().data.len(), 0xFFFC);
}
