//! The data format and the data bindings of a control: every byte is written out.

mod form_support;

use form_support::*;

/// The data of a form whose only control `T` stores `tail` after its position.
fn expected(type_code: u8, position: &[u8], tail: &[u8]) -> Vec<u8> {
    let mut body = form_record(&[], &[]);
    body.push(1);
    body.extend(record(1, None, "T", type_code, &[position, tail].concat()));
    body.extend([2, 4]);
    program_data(1, &body)
}

fn encode_control(class: &str, lines: &str) -> Vec<u8> {
    encode(&form(&control(class, "T", lines)))
}

fn block(members: &[&str]) -> String {
    format!(
        "BeginProperty DataFormat\n {}\n EndProperty",
        members.join("\n ")
    )
}

fn wide(text: &str) -> Vec<u8> {
    text.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

/// Signature, version, then type, first day, first week, format length, whether values
/// follow and the three value lengths.
fn header(numbers: [u32; 8]) -> Vec<u8> {
    let mut out = vec![0x50, 0x38, 0x26, 0x6B, 2, 0, 6, 0];
    out.extend(numbers.iter().flat_map(|n| n.to_le_bytes()));
    out
}

/// The locale and the sub-format type.
fn footer(locale: u32, sub_format: u32) -> Vec<u8> {
    [locale.to_le_bytes(), sub_format.to_le_bytes()].concat()
}

/// What a text box stores without a data format, and the code of one.
const TEXT_BOX: u8 = 2;
const TEXT_BOX_FORMAT: u8 = 56;
const CHECK_BOX: u8 = 5;
const CHECK_BOX_FORMAT: u8 = 47;

/// A text box's data with `object` as its data format.
fn text_box_with(object: &[u8]) -> Vec<u8> {
    let position = [&[4], &POSITION_BYTES[..]].concat();
    let tail = [&[18, 0, 0, TEXT_BOX_FORMAT], object].concat();
    expected(TEXT_BOX, &position, &tail)
}

#[test]
fn the_block_the_editor_writes() {
    let members = block(&[
        "Type = 1",
        "Format = \"0.00\"",
        "HaveTrueFalseNull = 0",
        "FirstDayOfWeek = 0",
        "FirstWeekOfYear = 0",
        "LCID = 1033",
        "SubFormatType = 3",
    ]);
    let object = [
        header([1, 0, 0, 4, 0, 0, 0, 0]),
        wide("0.00"),
        footer(1033, 3),
    ]
    .concat();
    assert_eq!(encode_control("TextBox", &members), text_box_with(&object));
}

#[test]
fn a_boolean_format_stores_its_three_strings() {
    let members = block(&[
        "Type = 5",
        "HaveTrueFalseNull = -1",
        "TrueValue = \"Yes\"",
        "FalseValue = \"No\"",
        "NullValue = \"\"",
        "FirstDayOfWeek = 1",
        "FirstWeekOfYear = 2",
        "LCID = 1031",
        "SubFormatType = 0",
    ]);
    let variant = [8, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
    let object = [
        header([5, 1, 2, 0, 1, 3, 2, 0]),
        variant.to_vec(),
        wide("Yes"),
        variant.to_vec(),
        wide("No"),
        variant.to_vec(),
        footer(1031, 0),
    ]
    .concat();
    assert_eq!(encode_control("TextBox", &members), text_box_with(&object));
}

#[test]
fn another_type_stores_only_the_lengths_of_the_values() {
    let members = block(&[
        "HaveTrueFalseNull = 1",
        "TrueValue = \"on\"",
        "FalseValue = \"off\"",
        "NullValue = \"-\"",
        "LCID = 9",
        "SubFormatType = 0",
    ]);
    let object = [header([0, 0, 0, 0, 0, 2, 3, 1]), footer(9, 0)].concat();
    assert_eq!(encode_control("TextBox", &members), text_box_with(&object));
}

#[test]
fn without_the_last_member_the_locale_is_zero() {
    for locale in [&["Type = 3", "LCID = 1033"][..], &["Type = 3"]] {
        let object = [header([3, 0, 0, 0, 0, 0, 0, 0]), footer(0, 0)].concat();
        assert_eq!(
            encode_control("TextBox", &block(locale)),
            text_box_with(&object)
        );
    }
}

#[test]
fn any_one_setting_makes_a_format_stored() {
    let empty = [0, 0, 0, 0, 0, 0, 0, 0];
    for (member, at) in [("FirstDayOfWeek = 2", 1), ("FirstWeekOfYear = 3", 2)] {
        let mut numbers = empty;
        numbers[at] = if at == 1 { 2 } else { 3 };
        let object = [header(numbers), footer(0, 0)].concat();
        assert_eq!(
            encode_control("TextBox", &block(&[member])),
            text_box_with(&object)
        );
    }
    let object = [header([0, 0, 0, 1, 0, 0, 0, 0]), wide("#"), footer(0, 0)].concat();
    assert_eq!(
        encode_control("TextBox", &block(&["Format = \"#\""])),
        text_box_with(&object)
    );
}

#[test]
fn the_format_a_control_has_anyway_is_not_stored() {
    // The locale and the sub-format type do not count.
    for (class, members) in [
        ("TextBox", &[][..]),
        ("TextBox", &["LCID = 1033", "SubFormatType = 2"]),
        ("TextBox", &["Format = \"\"", "Type = 0"]),
        ("CheckBox", &["Type = 4"]),
        ("PictureBox", &["Type = 2"]),
        ("Image", &["Type = 2"]),
        ("Label", &["HaveTrueFalseNull = 0", "TrueValue = \"a\""]),
    ] {
        assert_eq!(
            encode_control(class, &block(members)),
            encode_control(class, ""),
            "{class} {members:?}"
        );
    }
}

#[test]
fn the_type_a_check_box_has_anyway_is_its_own() {
    let position = [&[5], &POSITION_BYTES[..]].concat();
    let object = [header([0, 0, 0, 0, 0, 0, 0, 0]), footer(0, 0)].concat();
    let tail = [&[18, 0, 0, CHECK_BOX_FORMAT], &object[..]].concat();
    assert_eq!(
        encode_control("CheckBox", &block(&["Type = 0"])),
        expected(CHECK_BOX, &position, &tail)
    );
}

#[test]
fn a_missing_value_ends_the_reading() {
    // Nothing after the missing value is read, so the format is the one of a new
    // control.
    let members = block(&["HaveTrueFalseNull = 1", "FirstDayOfWeek = 4"]);
    assert_eq!(
        encode_control("TextBox", &members),
        encode_control("TextBox", "")
    );
}

#[test]
fn the_first_of_two_members_and_the_last_of_two_blocks_hold() {
    let lines = [
        block(&["Type = 6"]),
        block(&["Type = 1", "Type = 2", "LCID = 5", "SubFormatType = 1"]),
    ]
    .join("\n ");
    let object = [header([1, 0, 0, 0, 0, 0, 0, 0]), footer(5, 1)].concat();
    assert_eq!(encode_control("TextBox", &lines), text_box_with(&object));
}

#[test]
#[should_panic(expected = "the locale of the thread")]
fn a_stored_format_without_a_locale_is_not_written_yet() {
    encode_control("TextBox", &block(&["Type = 1", "SubFormatType = 0"]));
}

#[test]
#[should_panic(expected = "the locale of the thread")]
fn a_missing_value_after_others_is_not_written_yet() {
    let members = block(&["Type = 5", "HaveTrueFalseNull = 1", "TrueValue = \"a\""]);
    encode_control("TextBox", &members);
}

#[test]
#[should_panic(expected = "conversion of a number to a data format string")]
fn a_number_for_a_string_is_not_converted_yet() {
    encode_control("TextBox", &block(&["Format = 1"]));
}

#[test]
#[should_panic(expected = "conversion of a data format member to a whole number")]
fn a_string_for_a_number_is_not_converted_yet() {
    encode_control("TextBox", &block(&["Type = \"1\""]));
}
