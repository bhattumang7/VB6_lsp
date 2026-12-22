use encoding_rs::{UTF_8, WINDOWS_1252};
use vb6_typelib::{name_hash, name_hash_ansi};

#[test]
fn each_locale_folds_the_same_bytes_by_its_own_rules() {
    // `Name_Wy/é` in code page 1252.
    let name = b"Name_Wy/\xe9";
    let expected: [(u32, u32); 18] = [
        (0x0409, 0x0010_55a7),
        (0x0000, 0x0010_55a7),
        (0x0405, 0x0020_30a9),
        (0x040e, 0x0020_30a9),
        (0x0415, 0x0020_30a9),
        (0x041b, 0x0020_30a9),
        (0x0419, 0x0030_30a9),
        (0x0408, 0x0080_37e9),
        (0x040f, 0x0090_37f8),
        (0x041f, 0x00a0_3774),
        (0x0814, 0x00b0_3774),
        (0x1809, 0x00c0_3774),
        (0x040d, 0x00e0_3818),
        (0x0401, 0x00d0_3774),
        (0x0429, 0x00d0_3774),
        (0x1401, 0x00d0_3774),
        (0x000d, 0x0010_55a7),
        // A sort order in the high word is no locale with rules of its own.
        (0x1_0405, 0x0010_55a7),
    ];
    for (locale, hash) in expected {
        assert_eq!(name_hash_ansi(name, locale), hash, "{locale:#x}");
        assert_eq!(
            name_hash("Name_Wy/é", locale, WINDOWS_1252),
            hash,
            "{locale:#x}"
        );
    }
}

#[test]
fn case_is_dropped_and_the_name_ends_at_a_zero() {
    assert_eq!(name_hash_ansi(b"", 0x409), 0x0010_7015);
    assert_eq!(name_hash_ansi(b"IDispatch", 0x409), 0x0010_83d9);
    assert_eq!(name_hash_ansi(b"idispatch", 0x409), 0x0010_83d9);
    assert_eq!(name_hash_ansi(b"IDispatch\0more", 0x409), 0x0010_83d9);
    assert_eq!(
        name_hash("IDispatch\0more", 0x409, WINDOWS_1252),
        0x0010_83d9
    );
    assert_eq!(name_hash_ansi(b"stdole", 0x409), 0x0010_6093);
}

#[test]
fn only_the_first_255_bytes_of_a_converted_name_count() {
    let long = "a".repeat(300);
    assert_eq!(name_hash(&long, 0x409, WINDOWS_1252), 0x0010_57f4);
    assert_eq!(name_hash(&long[..255], 0x409, WINDOWS_1252), 0x0010_57f4);
    // Bytes given already converted are all hashed.
    assert_ne!(name_hash_ansi(long.as_bytes(), 0x409), 0x0010_57f4);
}

#[test]
fn east_asian_names_are_read_by_characters() {
    let expected: [(u32, &[u8], u32); 9] = [
        // Full-width `A`, the kana GA (two narrow bytes), then a narrow `A`.
        (0x0411, b"\x82\x60\x82\xaa\x41", 0x0040_6f0e),
        // A katakana, a single-byte kana, `@`, and a character with no narrow form.
        (0x0411, b"\x83\x41\xa1\xe0\x40\x81\x5c", 0x0040_dfe7),
        (0x0411, b"\x41\x82", 0x0040_1058),
        (0x0412, b"\xa3\xc1\xb0\xa1", 0x0050_82f0),
        (0x0804, b"\xa3\xc1\x81\xa1", 0x0060_5cb9),
        (0x0404, b"\xa2\xcf\x81\x40", 0x0070_7b7a),
        (0x0c04, b"\xa2\xcf", 0x0070_1058),
        (0x1004, b"\xa3\xc1", 0x0060_1058),
        (0x0004, b"\xa3\xc1", 0x0060_1058),
    ];
    for (locale, name, hash) in expected {
        assert_eq!(name_hash_ansi(name, locale), hash, "{locale:#x} {name:x?}");
    }
}

#[test]
#[should_panic(expected = "the code page lacks")]
fn a_character_outside_the_code_page_is_not_ported() {
    name_hash("\u{4e00}", 0x409, WINDOWS_1252);
}

#[test]
#[should_panic(expected = "over two bytes")]
fn a_long_name_of_a_wider_code_page_is_not_ported() {
    name_hash(&"é".repeat(200), 0x409, UTF_8);
}
