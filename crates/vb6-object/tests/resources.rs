mod common;

use std::io::Write;

use common::*;
use vb6_object::{ObjectBuilder, ObjectError, ResourceId, SectionFlags, SectionId};

use ResourceId::{Name, Number};

fn add(builder: &mut ObjectBuilder, kind: ResourceId, name: ResourceId, language: ResourceId, data: &[u8]) -> SectionId {
    let section = builder.add_resource(SectionFlags(0), kind, name, language).unwrap();
    builder.set_data(section, data).unwrap();
    section
}

fn units(text: &str) -> Vec<u8> {
    let mut bytes = shorts(&[text.len() as u16]);
    bytes.extend(text.encode_utf16().flat_map(u16::to_le_bytes));
    bytes
}

#[test]
fn one_resource() {
    let (mut builder, _) = program(&[]);
    builder.set_resource_version(3, 4);
    add(&mut builder, Number(10), Name(b"ab"), Number(1033), &[1, 2, 3]);
    let mut expected = Expected::new(&[]);
    let mut tree = directory((3, 4), 0, 1);
    tree.extend(words(&[10, 0x8000_0018]));
    tree.extend(directory((3, 4), 1, 0));
    tree.extend(words(&[0x8000_0058, 0x8000_0030]));
    tree.extend(directory((3, 4), 0, 1));
    tree.extend(words(&[1033, 0x48]));
    tree.extend(words(&[0, 3, 1200, 0]));
    tree.extend(units("AB"));
    expected.data[RSRC_1] = tree;
    expected.data[RSRC_2] = vec![1, 2, 3];
    expected.places = vec![at(RSRC_2, 0)];
    expected.relocations[RSRC_1] = vec![(0x48, FIRST, DIR32NB)];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn named_entries_come_first_and_newest_data_first() {
    let (mut builder, _) = program(&[]);
    add(&mut builder, Number(2), Number(1), Number(0), &[0xA1]);
    add(&mut builder, Name(b"t"), Number(1), Number(0), &[0xB1, 0xB2]);
    add(&mut builder, Number(1), Number(1), Number(0), &[]);
    let mut expected = Expected::new(&[]);
    // Root at 0, type directories at 40, name directories at 112, data entries at 184,
    // strings at 232.
    let mut tree = directory((0, 0), 1, 2);
    tree.extend(words(&[0x8000_00E8, 0x8000_0000 | 64]));
    tree.extend(words(&[1, 0x8000_0000 | 40]));
    tree.extend(words(&[2, 0x8000_0000 | 88]));
    // Type directories in the order 1, T, 2.
    for name_directory in [112u32, 136, 160] {
        tree.extend(directory((0, 0), 0, 1));
        tree.extend(words(&[1, 0x8000_0000 | name_directory]));
    }
    for entry in [184u32, 200, 216] {
        tree.extend(directory((0, 0), 0, 1));
        tree.extend(words(&[0, entry]));
    }
    for size in [0u32, 2, 1] {
        tree.extend(words(&[0, size, 1200, 0]));
    }
    tree.extend(units("T"));
    expected.data[RSRC_1] = tree;
    expected.data[RSRC_2] = vec![0xB1, 0xB2, 0xA1];
    // The empty resource and the one after it share a place.
    expected.places = vec![at(RSRC_2, 0), at(RSRC_2, 2)];
    expected.relocations[RSRC_1] =
        vec![(184, FIRST, DIR32NB), (200, FIRST, DIR32NB), (216, FIRST + 1, DIR32NB)];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn names_and_languages_are_sorted() {
    let (mut builder, _) = program(&[]);
    for name in [Name(b"b"), Number(20), Name(b"#7x"), Name(b"A"), Name(b"# -1"), Number(3)] {
        add(&mut builder, Number(1), name, Name(b"en"), &[]);
    }
    let object = write(builder);
    let tree = content(&object, RSRC_1);
    let word = |at: usize| u32::from_le_bytes(tree[at..at + 4].try_into().unwrap());
    // The name directory follows the root: two named entries and four numbered ones.
    assert_eq!(&tree[24..40], directory((0, 0), 2, 4));
    let entries: Vec<u32> = (0..6).map(|i| word(40 + 8 * i)).collect();
    let string = |entry: u32| {
        let at = (entry & 0x7FFF_FFFF) as usize;
        let length = usize::from(u16::from_le_bytes([tree[at], tree[at + 1]]));
        tree[at..at + 2 + 2 * length].to_vec()
    };
    assert_eq!(string(entries[0]), units("A"));
    assert_eq!(string(entries[1]), units("B"));
    assert_eq!(entries[2..], [3, 7, 20, u32::MAX]);
    // Each name has its own language directory with the named language.
    let language = word(40 + 6 * 8 + 16);
    assert_eq!(string(language), units("EN"));
}

#[test]
fn several_languages_of_one_name() {
    let (mut builder, _) = program(&[]);
    add(&mut builder, Number(1), Number(1), Number(9), &[9]);
    add(&mut builder, Number(1), Number(1), Number(7), &[7]);
    let mut expected = Expected::new(&[]);
    let mut tree = directory((0, 0), 0, 1);
    tree.extend(words(&[1, 0x8000_0018]));
    tree.extend(directory((0, 0), 0, 1));
    tree.extend(words(&[1, 0x8000_0030]));
    tree.extend(directory((0, 0), 0, 2));
    // The data entry of the newer language comes first.
    tree.extend(words(&[7, 0x50, 9, 0x60]));
    for _ in 0..2 {
        tree.extend(words(&[0, 1, 1200, 0]));
    }
    expected.data[RSRC_1] = tree;
    expected.data[RSRC_2] = vec![7, 9];
    expected.places = vec![at(RSRC_2, 0), at(RSRC_2, 1)];
    expected.relocations[RSRC_1] = vec![(0x50, FIRST, DIR32NB), (0x60, FIRST + 1, DIR32NB)];
    assert_eq!(write(builder), expected.bytes());
}

#[test]
fn a_resource_cannot_be_added_twice() {
    let (mut builder, _) = program(&[]);
    add(&mut builder, Name(b"t"), Name(b"n"), Number(0), &[]);
    let error = builder.add_resource(SectionFlags(0), Name(b"T"), Name(b"N"), Number(0)).unwrap_err();
    assert!(matches!(error, ObjectError::DuplicateResource));
    assert_eq!(error.to_string(), "duplicate resource");
    let long = [b'n'; 255];
    for (kind, name, language) in
        [(Name(&long), Number(0), Number(0)), (Number(0), Name(&long), Number(0)), (Number(0), Number(0), Name(&long))]
    {
        let result = builder.add_resource(SectionFlags(0), kind, name, language);
        assert!(matches!(result, Err(ObjectError::NameTooLong(_))));
    }
}

#[test]
fn large_resource_data_is_rounded_up() {
    for (length, size) in [(0xFFF0usize, 0xFFF0usize), (0xFFF1, 0xFFF4)] {
        let (mut builder, _) = program(&[]);
        add(&mut builder, Number(1), Number(1), Number(0), &vec![1; length]);
        let object = write(builder);
        assert_eq!(content(&object, RSRC_2).len(), size);
        assert_eq!(content(&object, RSRC_1)[76..80], words(&[size as u32]));
    }
}

#[test]
fn a_fixup_in_a_resource_is_counted_but_not_written() {
    let (mut builder, section) = program(&[0; 4]);
    let resource = add(&mut builder, Number(1), Number(1), Number(0), &[5; 4]);
    builder.add_fixup(here(resource, 0), here(section, 0), 0).unwrap();
    let object = write(builder);
    assert_eq!(header_word(&object, TEXT, 32), 1);
    assert_eq!(header_word(&object, TEXT, 24), header_word(&object, RSRC_1, 24));
    assert_eq!(content(&object, RSRC_2), [5; 4]);
}

#[test]
fn type_library() {
    let (mut builder, _) = program(&[]);
    assert_eq!(builder.type_library().unwrap(), None);
    add(&mut builder, Name(b"typelib"), Number(2), Number(0), &[2]);
    assert_eq!(builder.type_library().unwrap(), None);
    add(&mut builder, Name(b"TYPELIB"), Number(1), Number(9), &[9]);
    add(&mut builder, Name(b"TypeLib"), Number(1), Number(7), &[7, 7, 7]);
    assert_eq!(builder.type_library().unwrap(), Some(vec![7, 7, 7]));
    let streamed = builder.add_resource(SectionFlags(0), Name(b"TYPELIB"), Number(1), Number(1)).unwrap();
    assert!(matches!(builder.type_library(), Err(ObjectError::MissingContent(s)) if s == streamed));
    builder.open_stream(streamed).write_all(&[4; 5]).unwrap();
    assert_eq!(builder.type_library().unwrap(), Some(vec![4, 4, 4, 4, 4, 0, 0, 0]));
    let path = std::env::temp_dir().join(format!("vb6-object-{}-tlb", std::process::id()));
    std::fs::write(&path, [6; 5]).unwrap();
    let filed = builder.add_resource(SectionFlags(0), Name(b"TYPELIB"), Number(1), Number(2)).unwrap();
    builder.set_file(filed, &path, true).unwrap();
    assert_eq!(builder.type_library().unwrap(), Some(vec![6, 6, 6, 6, 6, 0, 0, 0]));
    drop(builder);
    assert!(!path.exists());
}

#[test]
fn many_resources_get_an_extended_relocation_count() {
    let (mut builder, _) = program(&[]);
    for kind in 0..256 {
        for name in 0..256 {
            add(&mut builder, Number(kind), Number(name), Number(0), &[]);
        }
    }
    let object = write(builder);
    assert_eq!(header_word(&object, RSRC_1, 32) & 0xFFFF, 0xFFFF);
    assert_eq!(header_word(&object, RSRC_1, 36), 0x4100_0040);
    let relocations = header_word(&object, RSRC_1, 24) as usize;
    assert_eq!(&object[relocations..relocations + 10], [words(&[0x1_0001, 0]), shorts(&[0])].concat());
    // The first data entry follows the root, 256 type and 65536 name directories.
    let entry = 16 + 8 * 256 + 16 * 256 + 8 * 65536 + 24 * 65536;
    assert_eq!(&object[relocations + 10..relocations + 20], [words(&[entry, FIRST]), shorts(&[DIR32NB])].concat());
}

#[test]
fn a_resource_name_is_widened_in_the_code_page_of_the_names() {
    let written = |name: &[u8]| {
        let (mut builder, _) = program(&[]);
        builder.set_code_page(encoding_rs::WINDOWS_1251);
        add(&mut builder, Number(10), Name(name), Number(0), &[1]);
        write(builder)
    };
    let object = written(b"a\xC0");
    let wide = [2u16, u16::from(b'A'), 0x410].map(u16::to_le_bytes).concat();
    assert_eq!(object.windows(wide.len()).filter(|&window| window == wide).count(), 1);
}

#[test]
#[should_panic(expected = "double-byte")]
fn a_double_byte_resource_name_is_not_supported() {
    let mut builder = ObjectBuilder::new(b"rt");
    builder.set_code_page(encoding_rs::SHIFT_JIS);
    add(&mut builder, Number(10), Name(b"\x82\xA0"), Number(0), &[1]);
}
