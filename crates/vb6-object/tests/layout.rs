mod common;

use std::io::{Seek, SeekFrom, Write};

use common::*;
use vb6_object::{ObjectBuilder, ObjectError, SectionFlags, SectionId};

#[test]
fn smallest_object() {
    let (builder, _) = program(&[1, 2, 3, 4]);
    let object = write(builder);
    let expected = Expected::new(&[1, 2, 3, 4]).bytes();
    assert_eq!(object, expected);
    assert_eq!(object.len(), 1128);
    // Machine, section count, time, symbol table, symbol count.
    assert_eq!(&object[..20], [shorts(&[0x14C, 13]), words(&[TIME, 656, 26, 0])].concat());
    let pointers: Vec<u32> = (0..13).map(|i| header_word(&object, i, 20)).collect();
    assert_eq!(pointers, [540, 608, 612, 616, 620, 636, 636, 636, 656, 656, 656, 656, 0]);
    let sizes: Vec<u32> = (0..13).map(|i| header_word(&object, i, 16)).collect();
    assert_eq!(sizes, [68, 4, 4, 4, 16, 0, 0, 20, 0, 0, 0, 0, 4]);
    assert_eq!(&object[1124..], words(&[4]));
}

#[test]
fn data_is_padded_to_four_bytes_and_the_later_data_replaces_the_earlier() {
    let (mut builder, section) = program(&[9; 12]);
    builder.set_data(section, &[1, 2, 3, 4, 5]).unwrap();
    assert_eq!(write(builder), Expected::new(&[1, 2, 3, 4, 5, 0, 0, 0]).bytes());
}

#[test]
fn empty_data_makes_an_empty_section() {
    let (builder, _) = program(&[]);
    assert_eq!(write(builder), Expected::new(&[]).bytes());
}

#[test]
fn file_name_is_cut_at_255_bytes() {
    let (builder, _) = program(&[]);
    let object = builder.write(&[b'n'; 300], TIME).unwrap();
    assert_eq!(content(&object, DEBUG), debug_record(&[b'n'; 255]));
}

/// A program whose only section has no content yet.
fn unfilled() -> (ObjectBuilder, SectionId) {
    let mut builder = ObjectBuilder::new(b"MSVBVM60.DLL");
    let section = builder.add_section(SectionFlags(0));
    builder.set_entry(here(section, 0));
    (builder, section)
}

/// Nine sections of one size, or fewer, each filled with its own number.
fn equal_sections(count: u8) -> Vec<u8> {
    let mut builder = ObjectBuilder::new(b"x");
    let sections: Vec<_> = (0..count).map(|i| code(&mut builder, &[i; 4])).collect();
    builder.set_entry(here(sections[0], 0));
    content(&write(builder), TEXT).iter().step_by(4).copied().collect()
}

#[test]
fn equal_sections_are_left_in_the_order_the_sort_leaves_them() {
    assert_eq!(equal_sections(1), [0]);
    assert_eq!(equal_sections(2), [1, 0]);
    assert_eq!(equal_sections(8), [1, 2, 3, 4, 5, 6, 7, 0]);
    // Above eight the middle one is taken as pivot and changes places with the first.
    assert_eq!(equal_sections(9), [4, 1, 2, 3, 0, 5, 6, 7, 8]);
}

#[test]
fn sections_go_by_class_downwards_then_by_size() {
    // (flags, words of data)
    let shapes: [(u32, usize); 20] = [
        (0x10, 7), (0x00, 3), (0x20, 9), (0x10, 2), (0x30, 1), (0x00, 8), (0xF0, 5), (0x20, 1), (0x10, 9), (0x00, 1),
        (0x40, 4), (0x40, 2), (0x00, 6), (0x20, 5), (0x30, 3), (0x80, 1), (0x10, 4), (0x00, 2), (0x50, 1), (0x60, 1),
    ];
    let mut builder = ObjectBuilder::new(b"x");
    let mut first = None;
    for (i, &(flags, size)) in shapes.iter().enumerate() {
        // Bits outside the class do not matter.
        let section = builder.add_section(SectionFlags(flags | 0x0F00_0001));
        builder.set_data(section, &words(&vec![i as u32; size])).unwrap();
        first.get_or_insert(section);
    }
    builder.set_entry(here(first.unwrap(), 0));

    let order = [6, 15, 19, 18, 11, 10, 4, 14, 7, 13, 2, 3, 16, 0, 8, 9, 17, 1, 12, 5];
    let expected: Vec<u8> = order.iter().flat_map(|&i| words(&vec![i as u32; shapes[i].1])).collect();
    let object = write(builder);
    assert_eq!(content(&object, TEXT), expected);
    // The entry is in the first section added.
    let before: usize = order.iter().take_while(|&&i| i != 0).map(|&i| shapes[i].1 * 4).sum();
    let symbols = header_word_at(&object, 8) as usize;
    let entry = symbols + 18 * 11 + 8;
    assert_eq!(header_word_at(&object, entry), before as u32);
}

fn header_word_at(object: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(object[at..at + 4].try_into().unwrap())
}

#[test]
fn changing_the_low_flags_changes_the_class() {
    let (mut builder, first) = program(&[1; 4]);
    let second = code(&mut builder, &[2; 8]);
    builder.set_section_flags(first, 0x10);
    builder.set_section_flags(second, 0x20);
    let mut expected = Expected::new(&[2, 2, 2, 2, 2, 2, 2, 2, 1, 1, 1, 1]);
    expected.entry = 8;
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn the_resource_bit_set_later_stops_padding() {
    let (mut builder, section) = program(&[]);
    builder.set_section_flags(section, 2);
    builder.set_data(section, &[7, 8]).unwrap();
    assert_eq!(write(builder), Expected::new(&[7, 8]).bytes());
}

#[test]
fn stream_content_is_padded_when_written() {
    let (mut builder, section) = unfilled();
    let other = builder.add_section(SectionFlags(0));
    let stream = builder.open_stream(other);
    stream.write_all(&[9; 3]).unwrap();
    let stream = builder.open_stream(section);
    stream.write_all(&[1, 2, 3, 4, 5]).unwrap();
    stream.seek(SeekFrom::Start(1)).unwrap();
    stream.write_all(&[6]).unwrap();
    // Three bytes come before five.
    let mut expected = Expected::new(&[9, 9, 9, 0, 1, 6, 3, 4, 5, 0, 0, 0]);
    expected.entry = 4;
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn a_new_stream_starts_empty_and_data_replaces_a_stream() {
    let (mut builder, section) = unfilled();
    builder.open_stream(section).write_all(&[1; 8]).unwrap();
    builder.open_stream(section).write_all(&[2; 4]).unwrap();
    let other = builder.add_section(SectionFlags(0x10));
    builder.open_stream(other).write_all(&[3; 16]).unwrap();
    builder.set_data(other, &[4; 4]).unwrap();
    let mut expected = Expected::new(&[4, 4, 4, 4, 2, 2, 2, 2]);
    expected.entry = 4;
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn large_data() {
    let data = vec![5; 0xFFF1];
    let (mut builder, section) = unfilled();
    builder.set_data(section, &data).unwrap();
    assert_eq!(builder.open_stream(section).position(), 0);
    builder.set_data(section, &data).unwrap();
    let mut padded = data;
    padded.resize(0xFFF4, 0);
    assert_eq!(content(&write(builder), TEXT), padded);
}

fn temporary(name: &str, data: &[u8]) -> std::path::PathBuf {
    let path = std::env::temp_dir().join(format!("vb6-object-{}-{name}", std::process::id()));
    std::fs::write(&path, data).unwrap();
    path
}

#[test]
fn file_content_is_read_when_written() {
    let path = temporary("plain", &[1; 5]);
    let (mut builder, section) = unfilled();
    builder.set_file(section, &path, false).unwrap();
    std::fs::write(&path, [2; 6]).unwrap();
    assert_eq!(write(builder), Expected::new(&[2, 2, 2, 2, 2, 2, 0, 0]).bytes());
    assert!(path.exists());
    std::fs::remove_file(path).unwrap();
}

#[test]
fn a_file_that_grew_is_written_whole_but_laid_out_at_its_first_size() {
    let path = temporary("grown", &[1; 4]);
    let (mut builder, section) = unfilled();
    let after = code(&mut builder, &[3; 8]);
    builder.set_file(section, &path, false).unwrap();
    builder.add_fixup(here(after, 0), here(after, 0), 0).unwrap();
    std::fs::write(&path, [2; 12]).unwrap();
    let object = write(builder);
    std::fs::remove_file(path).unwrap();
    let mut expected = Expected::new(&[[2; 12].as_slice(), &[0, 0, 0, 0, 3, 3, 3, 3]].concat());
    expected.relocations[TEXT] = vec![(4, FIRST, DIR32)];
    expected.places = vec![at(TEXT, 4)];
    assert_eq!(object, expected.bytes());
}

#[test]
fn a_temporary_file_is_deleted_with_the_builder() {
    let path = temporary("deleted", &[1; 4]);
    let kept = temporary("replaced", &[1; 4]);
    let (mut builder, section) = unfilled();
    let other = builder.add_section(SectionFlags(0));
    builder.set_file(section, &path, true).unwrap();
    // Asking once is enough, even if the file is named again.
    builder.set_file(section, &path, false).unwrap();
    builder.set_file(other, &kept, true).unwrap();
    builder.set_data(other, &[]).unwrap();
    write(builder);
    assert!(!path.exists());
    assert!(kept.exists());
    std::fs::remove_file(kept).unwrap();
}

#[test]
fn file_errors() {
    let (mut builder, _) = program(&[]);
    let other = builder.add_section(SectionFlags(0));
    let missing = std::env::temp_dir().join("vb6-object-no-such-file");
    assert!(matches!(builder.set_file(other, &missing, false), Err(ObjectError::Io(_))));
    let path = temporary("vanishing", &[1; 4]);
    builder.set_data(other, &[]).unwrap();
    let third = builder.add_section(SectionFlags(0));
    builder.set_file(third, &path, false).unwrap();
    std::fs::remove_file(path).unwrap();
    assert!(matches!(builder.write(FILE, TIME), Err(ObjectError::Io(_))));
}

#[test]
fn a_section_without_content_is_an_error() {
    let (mut builder, _) = program(&[]);
    let empty = builder.add_section(SectionFlags(0));
    let error = builder.write(FILE, TIME).unwrap_err();
    assert!(matches!(error, ObjectError::MissingContent(section) if section == empty));
    assert_eq!(error.to_string(), "section 1 has no content");
}

#[test]
fn an_entry_point_is_required() {
    let mut builder = ObjectBuilder::new(b"x");
    code(&mut builder, &[]);
    assert!(matches!(builder.write(FILE, TIME), Err(ObjectError::NoEntryPoint)));
    let (mut builder, _) = program(&[]);
    builder.set_entry(here(SectionId::UNINITIALIZED, 0));
    assert!(matches!(builder.write(FILE, TIME), Err(ObjectError::NoEntryPoint)));
}

#[test]
#[should_panic(expected = "add_resource")]
fn a_resource_section_needs_a_name() {
    ObjectBuilder::new(b"x").add_section(SectionFlags(2));
}

#[test]
#[should_panic(expected = "by a stream")]
fn data_cannot_become_a_stream() {
    let (mut builder, section) = program(&[]);
    builder.open_stream(section);
}

#[test]
#[should_panic(expected = "by a file")]
fn data_cannot_become_a_file() {
    let (mut builder, section) = program(&[]);
    let _ = builder.set_file(section, std::path::Path::new("unused"), false);
}

#[test]
#[should_panic(expected = "by a stream")]
fn a_file_cannot_become_a_stream() {
    let path = temporary("to-stream", &[]);
    let mut builder = ObjectBuilder::new(b"x");
    let section = builder.add_section(SectionFlags(0));
    builder.set_file(section, &path, true).unwrap();
    builder.open_stream(section);
}
