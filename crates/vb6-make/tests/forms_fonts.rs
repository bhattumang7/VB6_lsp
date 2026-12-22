//! The fonts of forms and controls in the compiled form data.

mod form_support;

use form_support::*;
use vb6_make::forms::{encode_form, Environment, FormError};

/// Version, charset, flags, weight, size times 10000, counted name.
fn font(name: &str, charset: u16, weight: u16, flags: u8, size: u32) -> Vec<u8> {
    let mut out = vec![1];
    out.extend(charset.to_le_bytes());
    out.push(flags);
    out.extend(weight.to_le_bytes());
    out.extend(size.to_le_bytes());
    out.push(name.len() as u8);
    out.extend(name.as_bytes());
    out
}

fn block(name: &str) -> String {
    format!(
        "BeginProperty Font\n Name = \"{name}\"\n Size = 9.75\n Charset = 0\n \
         Weight = 400\n Underline = 0\n Italic = 0\n Strikethrough = 0\n EndProperty"
    )
}

/// The record of a frame at [`POSITION`], first in the tab order, with a font or none.
fn frame(id: u8, name: &str, tab: u8, stored: Option<Vec<u8>>) -> Vec<u8> {
    let mut properties = [vec![5], POSITION_BYTES.to_vec(), vec![18, tab, 0]].concat();
    if let Some(stored) = stored {
        properties.push(27);
        properties.extend(stored);
    }
    record(id, None, name, 3, &properties)
}

fn form_with_font(stored: Vec<u8>) -> Vec<u8> {
    let stored = [vec![64], stored].concat();
    record(0, None, "F", 13, &[&SCALE[..], &CLIENT, &stored].concat())
}

fn body(form_record: Vec<u8>, controls: &[Vec<u8>]) -> Vec<u8> {
    let mut out = form_record;
    out.push(1);
    out.extend(controls.join(&3u8));
    out.extend([2, 4]);
    out
}

#[test]
fn a_control_without_font_lines_has_the_font_of_its_form() {
    let lines = format!(
        "{}\n{}",
        block("Arial"),
        control("Frame", "B", "TabIndex = 0")
    );
    let expected = body(
        form_with_font(font("Arial", 0, 400, 0, 97500)),
        &[frame(1, "B", 0, None)],
    );
    assert_eq!(body_of(&encode(&form(&lines))), expected);
}

#[test]
fn the_font_of_a_container_is_not_passed_on() {
    let inner = control("Frame", "Inner", "TabIndex = 1");
    let lines = format!(
        "Begin VB.Frame Outer\n TabIndex = 0\n {}\n {POSITION}\n {inner}\n End",
        block("Arial")
    );
    let mut expected = form_record(&[], &[]);
    expected.push(1);
    expected.extend(frame(1, "Outer", 0, Some(font("Arial", 0, 400, 0, 97500))));
    expected.push(1);
    expected.extend(frame(2, "Inner", 1, None));
    expected.extend([2, 2, 4]);
    assert_eq!(body_of(&encode(&form(&lines))), expected);
}

#[test]
fn separate_font_lines_change_the_starting_font() {
    let lines = [
        control(
            "Frame",
            "All",
            "TabIndex = 0\n FontName = \"symbol\"\n FontSize = 12\n FontBold = -1\n \
             FontItalic = -1\n FontUnderline = -1\n FontStrikethru = -1",
        ),
        control("Frame", "Size", "TabIndex = 1\n FontSize = 9.75"),
        control(
            "Frame",
            "Unchanged",
            "TabIndex = 2\n FontName = \"MS Sans Serif\"\n FontSize = 8.25\n FontBold = 0",
        ),
    ]
    .join("\n");
    // The unchanged one names a face the list of installed fonts lacks.
    let expected = body(
        form_record(&[], &[]),
        &[
            frame(1, "All", 0, Some(font("symbol", 2, 700, 0x0E, 120000))),
            frame(2, "Size", 1, Some(font("MS Sans Serif", 0, 400, 0, 97500))),
            frame(
                3,
                "Unchanged",
                2,
                Some(font("MS Sans Serif", 0xFFFF, 400, 0, 82500)),
            ),
        ],
    );
    assert_eq!(body_of(&encode(&form(&lines))), expected);
}

#[test]
fn font_lines_of_the_form_are_what_its_controls_start_with() {
    let lines = format!(
        "FontName = \"Arial\"\n FontItalic = -1\n{}\n{}",
        control("Frame", "Same", "TabIndex = 0"),
        control("Frame", "Upright", "TabIndex = 1\n FontItalic = 0")
    );
    let expected = body(
        form_with_font(font("Arial", 0, 400, 2, 82500)),
        &[
            frame(1, "Same", 0, None),
            frame(2, "Upright", 1, Some(font("Arial", 0, 400, 0, 82500))),
        ],
    );
    assert_eq!(body_of(&encode(&form(&lines))), expected);
}

#[test]
fn a_font_block_replaces_what_the_lines_set() {
    let lines = control(
        "Frame",
        "B",
        &format!("TabIndex = 0\n FontSize = 24\n {}", block("Arial")),
    );
    let expected = body(
        form_record(&[], &[]),
        &[frame(1, "B", 0, Some(font("Arial", 0, 400, 0, 97500)))],
    );
    assert_eq!(body_of(&encode(&form(&lines))), expected);
}

#[test]
fn font_names_and_sizes_a_control_refuses() {
    let long = "a".repeat(32);
    for (property, value) in [
        ("FontName", format!("\"{long}\"")),
        ("FontSize", "-1".to_string()),
        ("FontSize", "2161".to_string()),
        ("FontSize", "0".to_string()),
        ("FontSize", "0.00009".to_string()),
        // As a single this is just under one ten-thousandth.
        ("FontSize", "0.0001".to_string()),
    ] {
        let lines = control("Frame", "B", &format!("{property} = {value}"));
        assert_eq!(
            encode_with(&form(&lines), &[]),
            Err(FormError::Refused {
                control: "B".to_string(),
                property: property.to_string(),
                value,
            })
        );
    }
}

#[test]
fn the_longest_font_name_and_largest_size() {
    let name = "a".repeat(31);
    let lines = control(
        "Frame",
        "B",
        &format!("TabIndex = 0\n FontName = \"{name}\"\n FontSize = 2160"),
    );
    let expected = body(
        form_record(&[], &[]),
        &[frame(
            1,
            "B",
            0,
            Some(font(&name, 0xFFFF, 400, 0, 21_600_000)),
        )],
    );
    assert_eq!(body_of(&encode(&form(&lines))), expected);
}

#[test]
fn the_smallest_size_a_font_takes() {
    let lines = control("Frame", "B", "TabIndex = 0\n FontSize = 0.000125");
    let expected = body(
        form_record(&[], &[]),
        &[frame(1, "B", 0, Some(font("MS Sans Serif", 0, 400, 0, 1)))],
    );
    assert_eq!(body_of(&encode(&form(&lines))), expected);
}

#[test]
fn a_font_too_tall_for_the_screen_is_refused() {
    // The height in dots, whole points times pixels per inch, stays below 0x240000.
    let at = |pixels_per_inch_y, lines: &str| {
        let environment = Environment {
            pixels_per_inch_y,
            ..environment()
        };
        let source = form(&control("Frame", "B", lines));
        let parsed = vb6_formats::frm::parse_frm(&source).unwrap();
        encode_form(&parsed, &identity(), &environment, &|_: &str| None)
    };
    assert!(at(1093, "TabIndex = 0\n FontSize = 2158").is_ok());
    assert_eq!(
        at(1093, "TabIndex = 0\n FontSize = 2160"),
        Err(FormError::Refused {
            control: "B".to_string(),
            property: "FontSize".to_string(),
            value: "2160".to_string(),
        })
    );
}

#[test]
fn old_form_files_start_their_fonts_in_bold() {
    let regular = font("MS Sans Serif", 0, 400, 0, 82500);
    let bold = font("MS Sans Serif", 0, 700, 0, 82500);
    for version in ["1.00", "2.00"] {
        // The form and its controls start alike: the form's font differs from the
        // one a form has, a control's only when its own lines change it.
        let lines = [
            control("Frame", "A", "TabIndex = 0"),
            control("Frame", "B", "TabIndex = 1\n FontBold = 0"),
        ]
        .join("\n");
        let expected = body(
            form_with_font(bold.clone()),
            &[
                frame(1, "A", 0, None),
                frame(2, "B", 1, Some(regular.clone())),
            ],
        );
        let source = form(&lines).replace("5.00", version);
        assert_eq!(body_of(&encode(&source)), expected, "{version}");

        // A regular form does not make its controls regular.
        let lines = format!("FontBold = 0\n{}", control("Frame", "A", "TabIndex = 0"));
        let expected = body(
            form_record(&[], &[]),
            &[frame(1, "A", 0, Some(bold.clone()))],
        );
        let source = form(&lines).replace("5.00", version);
        assert_eq!(body_of(&encode(&source)), expected, "{version}");
    }
}

fn members(size: &str, italic: &str, weight: &str) -> String {
    format!(
        "BeginProperty Font\n Name = \"Arial\"\n Size = {size}\n Charset = 0\n \
         Weight = {weight}\n Underline = 0\n Italic = {italic}\n Strikethrough = 0\n EndProperty"
    )
}

fn stored(lines: &str) -> Vec<u8> {
    body_of(&encode(&form(lines))).to_vec()
}

#[test]
fn the_numbers_of_a_font_block_may_be_written_in_any_numeric_form() {
    let empty_form = |weight, flags, size| {
        let mut out = form_with_font(font("Arial", 0, weight, flags, size));
        out.extend([4]);
        out
    };
    for (size, stored_size) in [
        ("12", 120_000),
        ("&H10", 160_000),
        ("8.25", 82_500),
        ("14.", 140_000),
        (".5", 5_000),
        ("19660.9999", 196_609_999),
    ] {
        assert_eq!(
            stored(&members(size, "0", "400")),
            empty_form(400, 0, stored_size),
            "{size}"
        );
    }
    for italic in ["-1", "1", "0.5", "&H1"] {
        assert_eq!(
            stored(&members("8.25", italic, "400")),
            empty_form(400, 2, 82_500),
            "{italic}"
        );
    }
    for italic in ["0", "0.0", "-0"] {
        assert_eq!(
            stored(&members("8.25", italic, "400")),
            empty_form(400, 0, 82_500),
            "{italic}"
        );
    }
    assert_eq!(
        stored(&members("8.25", "0", "700.00")),
        empty_form(700, 0, 82_500)
    );
}

#[test]
fn a_member_that_is_no_number_or_text_is_a_load_error() {
    for (lines, property, value) in [
        (members("8.25", "True", "400"), "Italic", "True"),
        (members("+8", "0", "400"), "Size", "+8"),
        (members("8.25", "0", "bold"), "Weight", "bold"),
    ] {
        assert_eq!(
            encode_with(&form(&lines), &[]),
            Err(FormError::Refused {
                control: "F".into(),
                property: property.into(),
                value: value.into(),
            })
        );
    }
}

#[test]
fn the_last_of_two_font_blocks_is_the_font() {
    let lines = format!("{}\n{}", block("Courier"), members("12", "0", "400"));
    let mut expected = form_with_font(font("Arial", 0, 400, 0, 120_000));
    expected.push(4);
    assert_eq!(stored(&lines), expected);
}

/// A form whose font lines give a font unlike the default in every member, followed by
/// a block of `members`.
fn over_lines(members: &str) -> String {
    format!(
        "FontName = \"Courier\"\n FontSize = 12\n FontBold = -1\n FontItalic = -1\n \
         FontStrikethru = -1\n FontUnderline = -1\n BeginProperty Font\n {members}\n EndProperty"
    )
}

fn form_font(name: &str, charset: u16, weight: u16, flags: u8, size: u32) -> Vec<u8> {
    let mut out = form_with_font(font(name, charset, weight, flags, size));
    out.push(4);
    out
}

#[test]
fn a_member_a_font_block_lacks_stays_as_the_font_had_it() {
    let charset = (environment().face_charset)(b"Courier").map_or(u16::MAX, u16::from);
    for (members, expected) in [
        ("", form_font("Courier", charset, 700, 14, 120_000)),
        ("Name = \"Arial\"", form_font("Arial", charset, 700, 14, 120_000)),
        ("Name = \"COURIER\"", form_font("Courier", charset, 700, 14, 120_000)),
        ("Size = 8.25", form_font("Courier", charset, 700, 14, 82_500)),
        ("Charset = 2", form_font("Courier", 2, 700, 14, 120_000)),
        ("Weight = 100", form_font("Courier", charset, 100, 14, 120_000)),
        ("Italic = 0", form_font("Courier", charset, 700, 12, 120_000)),
        ("Underline = 0", form_font("Courier", charset, 700, 10, 120_000)),
        ("Strikethrough = 0", form_font("Courier", charset, 700, 6, 120_000)),
        // A number out of the 16-bit range does not convert.
        ("Charset = 40000", form_font("Courier", charset, 700, 14, 120_000)),
        ("Weight = -40000", form_font("Courier", charset, 700, 14, 120_000)),
        ("Bold = 0\n Other = \"x\"", form_font("Courier", charset, 700, 14, 120_000)),
        // The first of two members with one name is read.
        ("Weight = 100\n weight = 200", form_font("Courier", charset, 100, 14, 120_000)),
    ] {
        assert_eq!(stored(&over_lines(members)), expected, "{members}");
    }
}

#[test]
fn values_a_font_refuses() {
    let long = format!("\"{}\"", "a".repeat(32));
    for (property, value) in [
        ("Name", long.as_str()),
        ("Size", "0"),
        ("Size", "-0.0"),
        ("Size", "-8"),
        ("Size", "-8.25"),
        ("Size", "19661"),
        ("Charset", "256"),
        ("Charset", "-1"),
        ("Weight", "1001"),
        ("Weight", "-1"),
    ] {
        let lines = over_lines(&format!("{property} = {value}"));
        assert_eq!(
            encode_with(&form(&lines), &[]),
            Err(FormError::Refused {
                control: "F".into(),
                property: property.into(),
                value: value.into(),
            }),
            "{property} = {value}"
        );
    }
}

#[test]
fn the_largest_values_a_font_takes() {
    let name = "a".repeat(31);
    let members = format!("Name = \"{name}\"\n Charset = 255\n Weight = 1000");
    assert_eq!(
        stored(&over_lines(&members)),
        form_font(&name, 255, 1000, 14, 120_000)
    );
}

#[test]
fn every_member_of_every_font_block_has_to_read() {
    let bad = "BeginProperty Font\n Unused = yes\n EndProperty";
    for lines in [
        bad.to_string(),
        format!("{bad}\n{}", block("Arial")),
    ] {
        assert_eq!(
            encode_with(&form(&lines), &[]),
            Err(FormError::Refused {
                control: "F".into(),
                property: "Unused".into(),
                value: "yes".into(),
            })
        );
    }
}

#[test]
fn font_members_with_fractions_and_exponents_are_converted() {
    for (members, expected) in [
        // A size keeps four decimal places, halves going to the even one.
        ("Size = 8.25005", (400, 82_500)),
        ("Size = 8.25015", (400, 82_502)),
        ("Size = 8.250050001", (400, 82_501)),
        ("Size = 1.2e1", (400, 120_000)),
        ("Size = 1D1", (400, 100_000)),
        ("Size = 825d-2", (400, 82_500)),
        // A 16-bit member is rounded the same way.
        ("Weight = 100.5", (100, 82_500)),
        ("Weight = 101.5", (102, 82_500)),
        ("Weight = 2.5E2", (250, 82_500)),
        ("Weight = 100.500001", (101, 82_500)),
        // Out of the 16-bit range, it does not convert.
        ("Weight = 4e4", (400, 82_500)),
    ] {
        let lines = format!(
            "BeginProperty Font\n Name = \"Arial\"\n {members}\n EndProperty"
        );
        let start = if members.starts_with("Size") {
            "Weight = 400"
        } else {
            "Size = 8.25"
        };
        let lines = lines.replace("\n EndProperty", &format!("\n {start}\n EndProperty"));
        let (weight, size) = expected;
        assert_eq!(
            stored(&lines),
            form_font("Arial", 0, weight, 0, size),
            "{members}"
        );
    }
}

#[test]
fn a_face_name_kept_as_a_string_in_the_companion_file() {
    // It ends at its first NUL.
    let companion = [&12u32.to_le_bytes()[..], b"Courier\0junk"].concat();
    let lines = "BeginProperty Font\n Name = $\"F.frx\":0000\n Size = 12\n EndProperty";
    let mut expected = form_with_font(font("Courier", 0, 400, 0, 120_000));
    expected.push(4);
    assert_eq!(body_of(&encode_with(&form(lines), &companion).unwrap()), expected);
}

#[test]
fn a_quoted_string_may_carry_the_companion_mark() {
    let lines = "BeginProperty Font\n Name = $\"Courier\"\n Size = 12\n EndProperty";
    let mut expected = form_with_font(font("Courier", 0, 400, 0, 120_000));
    expected.push(4);
    assert_eq!(stored(lines), expected);
}

fn size_12_block(members: &str) -> String {
    format!("BeginProperty Font\n {members}\n EndProperty")
}

#[test]
fn members_written_as_text_are_converted() {
    let expected = |lines: &str| stored(&over_lines(lines));
    assert_eq!(
        expected("Name = \"Courier\"\n Size = \"14\"\n Charset = \"2\"\n Weight = \"500\"\n \
                  Underline = \"False\"\n Italic = \"0\"\n Strikethrough = \"True\""),
        form_font("Courier", 2, 500, 8, 140_000)
    );
}

#[test]
fn text_that_does_not_convert_leaves_the_font_as_it_was() {
    let unchanged = stored(&over_lines("Unused = 1"));
    for members in [
        "Size = \"large\"",
        "Charset = \"ansi\"",
        "Weight = \"70000\"",
        "Weight = \"\"",
        "Italic = \"perhaps\"",
        "Size = 1e30",
    ] {
        assert_eq!(stored(&over_lines(members)), unchanged, "{members}");
    }
}

#[test]
fn a_number_given_as_the_face_name_becomes_its_digits() {
    for (value, name) in [("12", "12"), ("-70000", "-70000"), ("1E2", "100")] {
        let lines = size_12_block(&format!("Name = {value}\n Size = 12"));
        let mut expected = form_with_font(font(name, 0, 400, 0, 120_000));
        expected.push(4);
        assert_eq!(stored(&lines), expected, "{value}");
    }
}

#[test]
fn a_member_held_in_the_companion_file_is_not_taken() {
    let unchanged = stored(&over_lines("Unused = 1"));
    let companion = [0u8; 8];
    for name in ["Name", "Size", "Charset", "Weight", "Italic", "Unused"] {
        // The very end of the file still holds it.
        for offset in ["0000", "0008"] {
            let lines = over_lines(&format!("{name} = \"F.frx\":{offset}"));
            let out = encode_with(&form(&lines), &companion).unwrap();
            assert_eq!(body_of(&out), unchanged, "{name}");
        }
    }
}

#[test]
fn a_member_that_points_nowhere_is_a_load_error() {
    let lines = over_lines("Size = \"F.frx\":0009");
    assert_eq!(
        encode_with(&form(&lines), &[0; 8]),
        Err(FormError::Refused {
            control: "F".into(),
            property: "Size".into(),
            value: "\"F.frx\":0009".into(),
        })
    );
    let lines = over_lines("Size = \"G.frx\":0000");
    assert_eq!(
        encode_with(&form(&lines), &[0; 8]),
        Err(FormError::MissingCompanion("G.frx".into()))
    );
}
