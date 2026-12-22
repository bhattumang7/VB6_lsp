//! The data format and the data bindings of a control: every byte is written out.

mod form_support;

use form_support::*;
use vb6_formats::frm::parse_frm;
use vb6_make::forms::encode_form;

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

/// The sixteen bytes of a value: its type and, from the ninth byte, its data.
fn variant(kind: u8, data: &[u8]) -> Vec<u8> {
    let mut out = vec![0; 16];
    out[0] = kind;
    out[8..8 + data.len()].copy_from_slice(data);
    out
}

/// The values a new object has: True, False and an empty string.
fn new_values() -> Vec<u8> {
    [
        variant(11, &[0xFF; 4]),
        variant(11, &[]),
        variant(8, &[]),
    ]
    .concat()
}

#[test]
fn a_format_without_a_locale_has_the_one_of_the_thread() {
    let members = block(&["Type = 1", "SubFormatType = 2"]);
    let object = [header([1, 0, 0, 0, 0, 0, 0, 0]), footer(1033, 2)].concat();
    assert_eq!(encode_control("TextBox", &members), text_box_with(&object));
}

#[test]
fn a_locale_that_is_no_whole_number_of_32_bits_is_the_one_of_the_thread() {
    let members = block(&["Type = 1", "LCID = 3000000000", "SubFormatType = 2"]);
    let object = [header([1, 0, 0, 0, 0, 0, 0, 0]), footer(1033, 2)].concat();
    assert_eq!(encode_control("TextBox", &members), text_box_with(&object));
}

#[test]
fn a_boolean_format_without_values_stores_the_ones_a_new_object_has() {
    let members = block(&["Type = 5", "HaveTrueFalseNull = -1", "FirstDayOfWeek = 4"]);
    // Nothing after the missing value is read.
    let object = [
        header([5, 0, 0, 0, 1, 0, 0, 0]),
        new_values(),
        footer(1033, 0),
    ]
    .concat();
    assert_eq!(encode_control("TextBox", &members), text_box_with(&object));
}

#[test]
fn a_missing_value_leaves_it_and_the_ones_after_it() {
    let members = block(&["Type = 5", "HaveTrueFalseNull = 1", "TrueValue = \"a\""]);
    let object = [
        header([5, 0, 0, 0, 1, 1, 0, 0]),
        variant(8, &[]),
        wide("a"),
        variant(11, &[]),
        variant(8, &[]),
        footer(1033, 0),
    ]
    .concat();
    assert_eq!(encode_control("TextBox", &members), text_box_with(&object));
}

#[test]
fn values_that_are_numbers_keep_the_type_of_the_number() {
    for (line, kind, data) in [
        ("-1", 2, (-1i16).to_le_bytes().to_vec()),
        ("32768", 3, 32768i32.to_le_bytes().to_vec()),
        ("1.0", 4, 1f32.to_le_bytes().to_vec()),
        ("1D3", 4, 1000f32.to_le_bytes().to_vec()),
        ("1.5E8", 5, 150_000_000f64.to_le_bytes().to_vec()),
        ("3000000000", 5, 3e9f64.to_le_bytes().to_vec()),
        ("-2.50", 6, (-25000i64).to_le_bytes().to_vec()),
        ("0.0", 6, vec![0; 8]),
    ] {
        let members = block(&[
            "Type = 5",
            "HaveTrueFalseNull = 1",
            &format!("TrueValue = {line}"),
            "FalseValue = \"\"",
            "NullValue = \"\"",
            "LCID = 7",
            "SubFormatType = 0",
        ]);
        let object = [
            header([5, 0, 0, 0, 1, 0, 0, 0]),
            variant(kind, &data),
            variant(8, &[]),
            variant(8, &[]),
            footer(7, 0),
        ]
        .concat();
        assert_eq!(
            encode_control("TextBox", &members),
            text_box_with(&object),
            "{line}"
        );
    }
}

#[test]
fn a_long_decimal_fills_the_whole_value() {
    // Scale, sign, then the high and low parts of the digits.
    for (line, decimal) in [
        (
            "-0.00001",
            [14, 0, 5, 0x80, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0],
        ),
        (
            "18446744073709551617",
            [14, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0],
        ),
    ] {
        let members = block(&[
            "Type = 5",
            "HaveTrueFalseNull = 1",
            "TrueValue = \"\"",
            "FalseValue = \"\"",
            &format!("NullValue = {line}"),
        ]);
        let object = [
            header([5, 0, 0, 0, 1, 0, 0, 0]),
            variant(8, &[]),
            variant(8, &[]),
            decimal.to_vec(),
            footer(0, 0),
        ]
        .concat();
        assert_eq!(
            encode_control("TextBox", &members),
            text_box_with(&object),
            "{line}"
        );
    }
}

#[test]
fn a_number_that_is_not_whole_is_rounded_half_to_even() {
    for (line, stored) in [
        ("2.5", 2),
        ("3.5", 4),
        ("1.4999", 1),
        ("2.50001", 3),
        ("0.3e1", 3),
    ] {
        let members = block(&[&format!("Type = {line}"), "LCID = 9", "SubFormatType = 0"]);
        let object = [header([stored, 0, 0, 0, 0, 0, 0, 0]), footer(9, 0)].concat();
        assert_eq!(
            encode_control("TextBox", &members),
            text_box_with(&object),
            "{line}"
        );
    }
}

#[test]
fn a_number_for_the_format_is_written_out_as_a_string() {
    for (line, format) in [
        ("1", "1"),
        ("-40000", "-40000"),
        ("12.50", "12.5"),
        ("-1.000001", "-1.000001"),
        ("2e9", "2000000000"),
        ("7.0", "7"),
    ] {
        let members = block(&[&format!("Format = {line}")]);
        let length = format.len() as u32;
        let object = [
            header([0, 0, 0, length, 0, 0, 0, 0]),
            wide(format),
            footer(0, 0),
        ]
        .concat();
        assert_eq!(
            encode_control("TextBox", &members),
            text_box_with(&object),
            "{line}"
        );
    }
}

#[test]
#[should_panic(expected = "as the user's locale does")]
fn a_fraction_below_one_for_the_format_is_not_written_yet() {
    encode_control("TextBox", &block(&["Format = 0.5"]));
}

#[test]
#[should_panic(expected = "more than 28 digits")]
fn a_number_longer_than_a_decimal_is_not_typed_yet() {
    encode_control("TextBox", &block(&["Type = 1e40"]));
}

#[test]
#[should_panic(expected = "conversion of a string data format member to a number")]
fn a_string_for_a_number_is_not_converted_yet() {
    encode_control("TextBox", &block(&["Type = \"1\""]));
}

#[test]
fn the_decimal_symbol_of_the_locale_reads_and_writes_the_numbers() {
    let members = block(&["Type = 2,5", "Format = 12,50"]);
    let source = form(&control("TextBox", "T", &members));
    let mut environment = environment();
    environment.decimal_symbol = ',';
    let out = encode_form(
        &parse_frm(&source).unwrap(),
        &identity(),
        &environment,
        &|_: &str| None,
    )
    .unwrap();
    let object = [
        header([2, 0, 0, 4, 0, 0, 0, 0]),
        wide("12,5"),
        footer(0, 0),
    ]
    .concat();
    assert_eq!(out, text_box_with(&object));
}
