//! Designer values that a control refuses, which stops the program from being made.

mod form_support;

use form_support::*;
use vb6_make::forms::FormError;

fn refused(control: &str, property: &str, value: &str) -> FormError {
    FormError::Refused {
        control: control.into(),
        property: property.into(),
        value: value.into(),
    }
}

fn error(lines: &str) -> FormError {
    encode_with(&form(lines), &[]).unwrap_err()
}

/// A frame named `B` at the origin with these lines.
fn frame(lines: &str) -> String {
    format!("Begin VB.Frame B\n TabIndex = 0\n {lines}\n End")
}

/// The data of a form with [`frame`] on it, of no size, must have these properties
/// around its tab index.
fn framed(lines: &str, before_tab: &[u8], after_tab: &[u8]) {
    let mut properties = vec![5];
    properties.extend([0; 8]);
    properties.extend_from_slice(before_tab);
    properties.extend([18, 0, 0]);
    properties.extend_from_slice(after_tab);
    let expected = body_with(&[record(1, None, "B", 3, &properties)]);
    assert_eq!(body_of(&encode(&form(&frame(lines)))), expected);
}

#[test]
fn a_negative_size_in_twips() {
    assert_eq!(
        error(&frame("Width = -15\n Height = 45")),
        refused("B", "Width", "-15")
    );
    assert_eq!(
        error(&frame("Width = 15\n Height = -0.6")),
        refused("B", "Height", "-0.6")
    );
    // Also the size of the form itself, which is otherwise not stored.
    assert_eq!(error(" Width = -1"), refused("F", "Width", "-1"));
    assert_eq!(error(" Height = -1"), refused("F", "Height", "-1"));
}

#[test]
fn a_negative_size_in_other_units_loses_its_sign() {
    let inner = frame("Width = -150\n Height = -120");
    let output = encode(&form(&format!(" ScaleMode = 3\n{inner}")));
    let mut frame_properties = vec![5];
    frame_properties.extend([0i16, 0, 150, 120].iter().flat_map(|n| n.to_le_bytes()));
    frame_properties.extend([18, 0, 0]);
    // Scale mode pixels: a fractional unit and transparent text.
    let mut body = record(0, None, "F", 13, &[&[25, 3, 0, 0x43, 0][..], &CLIENT].concat());
    body.push(1);
    body.extend(record(1, None, "B", 3, &frame_properties));
    body.extend([2, 4]);
    assert_eq!(body_of(&output), body);
}

#[test]
fn a_negative_tab_index() {
    assert_eq!(
        error("Begin VB.CommandButton C\n TabIndex = -1\n Width = 0\n Height = 0\n End"),
        refused("C", "TabIndex", "-1")
    );
}

#[test]
fn a_number_past_the_last_of_a_property_with_fixed_choices() {
    assert_eq!(error(" DrawStyle = 7"), refused("F", "DrawStyle", "7"));
    assert_eq!(error(" DrawStyle = 256"), refused("F", "DrawStyle", "256"));
    // A negative number is read as a large one.
    assert_eq!(error(" DrawStyle = -1"), refused("F", "DrawStyle", "-1"));
    assert_eq!(
        error(&frame("BorderStyle = 2\n Width = 0\n Height = 0")),
        refused("B", "BorderStyle", "2")
    );
    // The last choice is taken.
    framed("BorderStyle = 0\n Width = 0\n Height = 0", &[], &[34, 0]);
}

#[test]
fn choices_of_a_property_that_is_not_stored() {
    let source = "VERSION 5.00\nBegin VB.UserControl U\n DataBindingBehavior = 3\nEnd\n";
    assert_eq!(
        encode_with(source, &[]),
        Err(refused("U", "DataBindingBehavior", "3"))
    );
}

#[test]
fn a_mouse_pointer_is_one_of_the_first_sixteen_or_the_custom_one() {
    assert_eq!(
        error(" MousePointer = 16"),
        refused("F", "MousePointer", "16")
    );
    assert_eq!(
        error(" MousePointer = 98"),
        refused("F", "MousePointer", "98")
    );
    assert_eq!(
        error(" MousePointer = -1"),
        refused("F", "MousePointer", "-1")
    );
    for pointer in [15u8, 99] {
        framed(
            &format!("MousePointer = {pointer}\n Width = 0\n Height = 0"),
            &[11, pointer],
            &[],
        );
    }
}

#[test]
fn a_menu_caption_that_is_too_long() {
    let menu = |caption: &str| format!("Begin VB.Menu M\n Caption = \"{caption}\"\n End");
    let long = "a".repeat(236);
    assert_eq!(
        error(&menu(&long)),
        refused("M", "Caption", &format!("\"{long}\""))
    );
    let longest = "a".repeat(235);
    let mut properties = vec![3];
    properties.extend(text(&longest));
    let mut body = form_record(&[], &[]);
    body.push(5);
    body.extend(record(1, None, "M", 19, &properties));
    body.extend([3, 4]);
    assert_eq!(body_of(&encode(&form(&menu(&longest)))), body);
}

#[test]
fn access_keys_that_are_too_long() {
    let keys = "a".repeat(257);
    let source = format!("VERSION 5.00\nBegin VB.UserControl U\n AccessKeys = \"{keys}\"\nEnd\n");
    assert_eq!(
        encode_with(&source, &[]),
        Err(refused("U", "AccessKeys", &format!("\"{keys}\"")))
    );
}

#[test]
fn of_a_repeated_line_the_last_one_holds() {
    framed(
        "BorderStyle = 2\n BorderStyle = 0\n Width = -1\n Width = 0\n Height = 0",
        &[],
        &[34, 0],
    );
    assert_eq!(
        error(" DrawStyle = 1\n DrawStyle = 7"),
        refused("F", "DrawStyle", "7")
    );
}

/// The form's data, or the line it refuses, for a text box with these lines.
fn text_box(lines: &str) -> Result<Vec<u8>, FormError> {
    let lines = format!("{lines}\n TabIndex = 0");
    encode_with(&form(&control("TextBox", "C", &lines)), &[])
}

fn line_of_c(property: &str, value: &str) -> Result<Vec<u8>, FormError> {
    Err(FormError::Refused {
        control: "C".to_string(),
        property: property.to_string(),
        value: value.to_string(),
    })
}

#[test]
fn every_line_is_read_as_the_type_of_its_property() {
    let refused: [(&str, &[&str]); 8] = [
        // A 16-bit number: hexadecimal is not taken as signed.
        ("TabIndex", &["32768", "&HFFFF", "1.5", "+1", "1 2", "1x", "&", "&B1"]),
        // A 32-bit number.
        ("MaxLength", &["2147483648", "-2147483649", "&H100000000", "&H1&&"]),
        ("Locked", &["32768", "Yes", "1.0"]),
        ("BackColor", &["QBColor(16)", "QBColor(-1)", "4294967296", "Red"]),
        (
            "Left",
            &["1,5", "&H10", "1e39", "1e-39", "twelve", "00000000000000000000000000000001"],
        ),
        ("MousePointer", &["256", "-1"]),
        ("Index", &["-1", "x"]),
        ("Text", &["nothing", "\"open", "5"]),
    ];
    for (property, values) in refused {
        for value in values {
            let lines = format!("{property} = {value}");
            assert_eq!(text_box(&lines), line_of_c(property, value), "{lines}");
            // A later line that does read does not make up for it.
            let good = match property {
                "Text" => "\"a\"",
                _ => "1",
            };
            let lines = format!("{property} = {value}\n {property} = {good}");
            assert_eq!(text_box(&lines), line_of_c(property, value), "{lines}");
        }
    }
    assert_eq!(text_box("Font = 1"), line_of_c("Font", "1"));
    assert_eq!(text_box("DataFormat = 1"), line_of_c("DataFormat", "1"));
}

#[test]
fn texts_that_read_as_their_types() {
    // Each pair gives the same data.
    for (given, same) in [
        ("MaxLength = &H10", "MaxLength = 16"),
        ("MaxLength = &O20&", "MaxLength = 16"),
        ("MaxLength = 16 ", "MaxLength = 16"),
        ("MaxLength = -2147483648", "MaxLength = &H80000000"),
        ("Locked = True", "Locked = -1"),
        ("Locked = false", "Locked = 0"),
        ("Locked = 2", "Locked = -1"),
        ("BackColor = QBColor(1)", "BackColor = &H800000"),
        ("BackColor = qbcolor(15)", "BackColor = &HFFFFFF"),
        ("BackColor = &HFFFF", "BackColor = 65535"),
        // Seven and sixteen pixels a character, at 15 and 12 twips a pixel.
        ("Left = Char(2)", "Left = 210"),
        ("Top = Char(2)", "Top = 384"),
    ] {
        // The later of two lines holds.
        let encoded = |line: &str| {
            encode_with(
                &form(&format!(
                    "Begin VB.TextBox C\n TabIndex = 0\n {POSITION}\n {line}\n End"
                )),
                &[],
            )
        };
        assert_eq!(encoded(given), encoded(same), "{given}");
        assert!(encoded(given).is_ok(), "{given}");
    }
    assert_eq!(text_box("Left = Char(401)"), line_of_c("Left", "Char(401)"));
    assert_eq!(text_box("Left = Char(-1)"), line_of_c("Left", "Char(-1)"));
}

#[test]
fn a_number_with_a_fraction_is_the_longest_the_text_starts_with() {
    // Each pair gives the same data.
    for (given, same) in [("1-5", "1"), ("", "0"), ("-", "0"), ("2e", "2"), ("1e-50", "0")] {
        let encoded = |value: &str| text_box(&format!("Left = {value}"));
        if given == "1e-50" {
            assert_eq!(encoded(given), line_of_c("Left", given));
        } else {
            assert_eq!(encoded(given), encoded(same), "{given:?}");
        }
    }
}
