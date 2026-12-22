//! Values of designer lines on a system with double-byte character support.

mod form_support;

use form_support::*;
use vb6_formats::frm::parse_frm;
use vb6_make::forms::{encode_form, Environment, FormError, HalfWidth};

fn encode_in(source: &str, environment: &Environment) -> Result<Vec<u8>, FormError> {
    let form = parse_frm(source).unwrap();
    encode_form(&form, &identity(), environment, &|_| None)
}

fn double_byte(pairs: &[(&str, &str)]) -> Environment {
    Environment {
        half_width: Some(
            pairs
                .iter()
                .map(|(text, narrow)| HalfWidth {
                    text: japanese(text),
                    narrow: japanese(narrow),
                })
                .collect(),
        ),
        ..japanese_system()
    }
}

fn japanese_system() -> Environment {
    Environment {
        code_page: 932,
        ..environment()
    }
}

fn japanese(text: &str) -> Vec<u8> {
    encoding_rs::SHIFT_JIS.encode(text).0.into_owned()
}

/// A command button with `line` after its position.
fn button(line: &str) -> String {
    form(&control("CommandButton", "C", line))
}

fn button_data() -> Vec<u8> {
    let plain = [4, 120, 0, 240, 0, 0xBF, 4, 0xEF, 1, 17, 0, 0];
    program_data(1, &body_with(&[record(1, None, "C", 4, &plain)]))
}

/// What the same line in plain characters gives.
fn plain(line: &str) -> Vec<u8> {
    encode(&button(line))
}

#[test]
fn a_value_that_is_not_a_string_is_read_in_half_width() {
    let environment = double_byte(&[("\u{FF17}", "7")]);
    let out = encode_in(&button("TabIndex = \u{FF17}"), &environment).unwrap();
    assert_eq!(out, plain("TabIndex = 7"));
    let environment = double_byte(&[("\u{FF26}\u{FF41}\u{FF4C}\u{FF53}\u{FF45}", "False")]);
    let out = encode_in(
        &button("Enabled = \u{FF26}\u{FF41}\u{FF4C}\u{FF53}\u{FF45}"),
        &environment,
    )
    .unwrap();
    assert_eq!(out, plain("Enabled = False"));
}

#[test]
fn the_expected_bytes_of_a_converted_position() {
    let source = form(
        "Begin VB.CommandButton C\n Left = \u{FF11}\n Top = 240\n Width = 1215\n \
         Height = 495\n End",
    );
    let out = encode_in(&source, &double_byte(&[("\u{FF11}", "120")])).unwrap();
    assert_eq!(out, button_data());
}

#[test]
fn a_character_measure_is_converted_before_it_is_read() {
    let wide = "\u{FF23}har(\u{FF12})";
    let source = form(&format!(
        "Begin VB.CommandButton C\n Left = {wide}\n Top = 240\n Width = 1215\n \
         Height = 495\n End"
    ));
    let out = encode_in(&source, &double_byte(&[(wide, "Char(2)")])).unwrap();
    let properties = [4, 210, 0, 240, 0, 0xBF, 4, 0xEF, 1, 17, 0, 0];
    assert_eq!(
        out,
        program_data(1, &body_with(&[record(1, None, "C", 4, &properties)]))
    );
}

#[test]
fn quoted_values_are_not_converted_but_stored_in_the_code_page() {
    let source = button("Caption = \"\u{FF21}\"");
    let out = encode_in(&source, &double_byte(&[])).unwrap();
    let properties = [1, 2, 0, 0x82, 0x60, 0, 4, 120, 0, 240, 0, 0xBF, 4, 0xEF, 1, 17, 0, 0];
    assert_eq!(
        out,
        program_data(1, &body_with(&[record(1, None, "C", 4, &properties)]))
    );
}

#[test]
fn a_value_without_a_half_width_form_is_asked_for() {
    assert_eq!(
        encode_in(&button("TabIndex = \u{FF17}"), &double_byte(&[])),
        Err(FormError::MissingHalfWidth {
            control: "C".into(),
            property: "TabIndex".into(),
        })
    );
}

#[test]
fn other_systems_read_the_characters_as_they_are() {
    assert_eq!(
        encode_in(&button("TabIndex = \u{FF17}"), &japanese_system()),
        Err(FormError::Refused {
            control: "C".into(),
            property: "TabIndex".into(),
            value: "\u{FF17}".into(),
        })
    );
}

#[test]
fn only_the_first_128_bytes_of_a_value_are_read() {
    let line = format!("TabIndex = {}12", "0".repeat(127));
    assert_eq!(encode(&button(&line)), plain("TabIndex = 1"));
    let line = format!("TabIndex = {}12", "0".repeat(126));
    assert_eq!(encode(&button(&line)), plain("TabIndex = 12"));
    let line = format!("TabIndex = {}12", "0".repeat(127));
    let out = encode_in(&button(&line), &double_byte(&[])).unwrap();
    assert_eq!(out, plain("TabIndex = 1"));
}

#[test]
fn a_member_of_a_property_block_is_cut_alike() {
    let block = |charset: &str| {
        button(&format!(
            "BeginProperty Font\n Name = \"Arial\"\n Charset = {charset}\n EndProperty"
        ))
    };
    let long = format!("{}12", "0".repeat(127));
    assert_eq!(encode(&block(&long)), encode(&block("1")));
    assert_ne!(encode(&block(&long)), encode(&block("12")));
}

/// The value `text` is read as the bytes `read`, which the system takes for `12`.
fn assert_read_as(text: &str, read: &[u8]) {
    let environment = Environment {
        half_width: Some(vec![HalfWidth {
            text: read.to_vec(),
            narrow: b"12".to_vec(),
        }]),
        ..japanese_system()
    };
    let out = encode_in(&button(&format!("TabIndex = {text}")), &environment);
    assert_eq!(out, Ok(plain("TabIndex = 12")), "{text}");
}

#[test]
fn the_cut_counts_bytes_and_may_split_a_character() {
    let text = format!("1{}", "\u{FF10}".repeat(100));
    let bytes = japanese(&text);
    assert_eq!((bytes.len(), bytes[127]), (201, 0x82));
    assert_read_as(&text, &bytes[..128]);
}

#[test]
fn a_value_with_a_colon_or_backslash_is_read_further() {
    let zeros = |count| "\u{FF10}".repeat(count);
    // At the second byte, and at the last from which it still counts.
    for text in [
        format!("1\\{}", zeros(200)),
        format!("{}\\{}", zeros(64), zeros(200)),
    ] {
        assert_read_as(&text, &japanese(&text)[..260]);
    }
    // Past the shorter limit, and as the first byte, it does not count.
    for text in [
        format!("1{}:{}", zeros(64), zeros(200)),
        format!("\\{}", zeros(200)),
    ] {
        assert_read_as(&text, &japanese(&text)[..128]);
    }
    // The second byte of a double-byte character may be a backslash.
    let text = format!("\u{30BD}{}", zeros(200));
    assert_eq!(japanese(&text)[..2], [0x83, b'\\']);
    assert_read_as(&text, &japanese(&text)[..260]);
}

/// A `:` within what is read makes the value a reference into a companion file, not a
/// number: the file is what stands before it.
#[test]
fn a_number_with_a_colon_is_a_companion_reference() {
    let zeros = |count| "\u{FF10}".repeat(count);
    for (text, value) in [
        (format!("1:{}", zeros(200)), format!("\"1\":{}", zeros(129))),
        (":0".to_string(), "\"\":0".to_string()),
    ] {
        let line = button(&format!("TabIndex = {text}"));
        assert_eq!(
            encode_in(&line, &japanese_system()),
            Err(FormError::Refused {
                control: "C".to_string(),
                property: "TabIndex".to_string(),
                value,
            })
        );
    }
}

#[test]
fn text_that_the_code_page_does_not_hold_is_refused() {
    assert_eq!(
        encode_in(&button("TabIndex = \u{FF17}"), &environment()),
        Err(FormError::Unmappable("\u{FF17}".into()))
    );
}

/// The decimal symbol stands for the first `.` before the conversion, so a full-width
/// period stays a `.`, which is then not a decimal symbol.
#[test]
fn the_decimal_symbol_is_put_in_before_the_conversion() {
    let text = "1\u{FF0C}5";
    let environment = Environment {
        decimal_symbol: ',',
        ..double_byte(&[(text, "1,5"), ("1\u{FF0E}5", "1.5")])
    };
    let lines = |left: &str| {
        form(&format!(
            "Begin VB.CommandButton C\n Left = {left}\n Top = 240\n Width = 1215\n \
             Height = 495\n End"
        ))
    };
    assert_eq!(
        encode_in(&lines(text), &environment).unwrap(),
        encode_in(&lines("1.5"), &environment).unwrap()
    );
    assert_eq!(
        encode_in(&lines("1\u{FF0E}5"), &environment),
        Err(FormError::Refused {
            control: "C".into(),
            property: "Left".into(),
            value: "1\u{FF0E}5".into(),
        })
    );
}

/// A button whose font is named `face`.
fn faced(face: &str) -> String {
    button(&format!(
        "BeginProperty Font\n Name = \"{face}\"\n EndProperty"
    ))
}

#[test]
fn a_face_name_is_measured_in_characters_and_compared_as_characters() {
    let system = japanese_system();
    // Sixteen double-byte characters are 32 bytes and are stored.
    let face = "\u{30BD}".repeat(16);
    let stored = encode_in(&faced(&face), &system).unwrap();
    let bytes = japanese(&face);
    assert_eq!(stored.windows(33).filter(|w| w[0] == 32 && w[1..] == bytes[..]).count(), 1);
    // More bytes than that have no stored form.
    for face in [
        format!("{face}a"),
        "\u{30BD}".repeat(17),
        "\u{30BD}".repeat(31),
    ] {
        assert_eq!(
            encode_in(&faced(&face), &system),
            Err(FormError::FaceNameTooLong("C".into())),
            "{face}"
        );
    }
    assert_eq!(
        FormError::FaceNameTooLong("C".into()).to_string(),
        "the font name of C is longer than 32 bytes"
    );
    // Thirty-two characters are refused whatever their size in bytes.
    let long = "a".repeat(32);
    assert_eq!(
        encode_in(&faced(&long), &system),
        Err(FormError::Refused {
            control: "C".into(),
            property: "Name".into(),
            value: format!("\"{long}\""),
        })
    );
    // The second bytes of these two characters differ as `A` and `a` do.
    let (first, second) = ("\u{30A2}", "\u{30C2}");
    assert_eq!(japanese(first), [0x83, b'A']);
    assert_eq!(japanese(second), [0x83, b'a']);
    let mut system = japanese_system();
    system.default_font.name = japanese(first);
    let stored = encode_in(&faced(second), &system).unwrap();
    assert!(stored.windows(3).any(|w| w == [2, 0x83, b'a']));
}

#[test]
fn text_is_converted_both_ways_by_the_system() {
    use vb6_make::forms::value::ansi;
    assert_eq!(ansi("", 932), Ok(Vec::new()));
    assert_eq!(ansi("\u{4E00}", 950), Ok(vec![0xA4, 0x40]));
    assert_eq!(ansi("\u{FF17}", 932), Ok(vec![0x82, 0x56]));
    // A character that has only a look-alike in the code page is not held by it.
    assert_eq!(
        ansi("\u{FF21}", 1252),
        Err(FormError::Unmappable("\u{FF21}".into()))
    );
    assert_eq!(ansi("a", 4), Err(FormError::NoCodePage(4)));
    assert_eq!(
        FormError::NoCodePage(4).to_string(),
        "code page 4 cannot be converted"
    );
}
