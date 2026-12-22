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
                    text: text.to_string(),
                    narrow: narrow.to_string(),
                })
                .collect(),
        ),
        ..environment()
    }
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
fn quoted_values_are_not_converted() {
    let line = "Caption = \"\u{E9}\"";
    let out = encode_in(&button(line), &double_byte(&[])).unwrap();
    assert_eq!(out, plain(line));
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
        encode_in(&button("TabIndex = \u{FF17}"), &environment()),
        Err(FormError::Refused {
            control: "C".into(),
            property: "TabIndex".into(),
            value: "\u{FF17}".into(),
        })
    );
}

#[test]
fn only_the_first_260_characters_of_a_value_are_read() {
    let line = format!("TabIndex = {}12", "0".repeat(259));
    assert_eq!(encode(&button(&line)), plain("TabIndex = 1"));
    let line = format!("TabIndex = {}12", "0".repeat(258));
    assert_eq!(encode(&button(&line)), plain("TabIndex = 12"));
    let out = encode_in(&button(&line), &double_byte(&[])).unwrap();
    assert_eq!(out, plain("TabIndex = 12"));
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
