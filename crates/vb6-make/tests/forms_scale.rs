//! The coordinate system and drawing state of forms and picture boxes.

mod form_support;

use form_support::*;
use vb6_formats::frm::parse_frm;
use vb6_make::forms::{encode_form, ClientArea, FormError};

fn bad(control: &str, property: &str, value: &str) -> FormError {
    FormError::Refused {
        control: control.to_string(),
        property: property.to_string(),
        value: value.to_string(),
    }
}

fn encode_with_areas(source: &str, areas: &[ClientArea]) -> Result<Vec<u8>, FormError> {
    let mut environment = environment();
    environment.client_areas = areas.to_vec();
    encode_form(
        &parse_frm(source).unwrap(),
        &identity(),
        &environment,
        &|_: &str| None,
    )
}

fn area(control: &str, index: Option<i16>, width: i32, height: i32) -> ClientArea {
    ClientArea {
        control: control.to_string(),
        index,
        width,
        height,
    }
}

/// The record of a form whose scale mode property holds `scale`, with these client lines.
fn form_with_scale(scale: &[u8], client: &[u8]) -> Vec<u8> {
    let mut properties = vec![25];
    properties.extend_from_slice(scale);
    properties.extend_from_slice(client);
    record(0, None, "F", 13, &properties)
}

/// A user-defined scale as it is stored.
fn user(numbers: [f32; 4], state: u8) -> Vec<u8> {
    let mut out = vec![0, 0];
    out.extend(numbers.iter().flat_map(|n| n.to_le_bytes()));
    out.extend([state, 0]);
    out
}

fn body_of_form(lines: &str, areas: &[ClientArea]) -> Vec<u8> {
    body_of(&encode_with_areas(&form(lines), areas).unwrap()).to_vec()
}

fn empty(scale: &[u8]) -> Vec<u8> {
    let mut body = form_with_scale(scale, &CLIENT);
    body.push(4);
    body
}

#[test]
fn the_drawing_state_of_each_setting() {
    for (lines, state) in [
        ("", 0x42),
        (" AutoRedraw = 0", 0x42),
        (" AutoRedraw = -1  'True", 0x62),
        (" FontTransparent = 0", 0x40),
        (" AutoRedraw = -1\n FontTransparent = 0", 0x60),
    ] {
        assert_eq!(body_of_form(lines, &[]), empty(&[1, 0, state, 0]), "{lines}");
    }
    assert_eq!(
        body_of_form(" ScaleMode = 3\n AutoRedraw = -1", &[]),
        empty(&[3, 0, 0x63, 0])
    );
}

#[test]
fn a_user_scale_without_a_size_counts_in_twips() {
    assert_eq!(
        body_of_form(" ScaleMode = 0", &[]),
        empty(&user([0.0, 0.0, 1.0, 1.0], 0x43))
    );
    assert_eq!(
        body_of_form(" ScaleLeft = 5\n ScaleMode = 0\n ScaleTop = -2.5", &[]),
        empty(&user([5.0, -2.5, 1.0, 1.0], 0x43))
    );
}

#[test]
fn a_user_scale_divides_the_client_area() {
    let lines = " ScaleHeight = 100\n ScaleMode = 0\n ScaleWidth = -200";
    // 300 pixels of 15 twips over -200 units, 200 pixels of 12 twips over 100.
    assert_eq!(
        body_of_form(lines, &[area("f", None, 300, 200)]),
        empty(&user([0.0, 0.0, -22.5, 24.0], 0x43))
    );
    // One side alone.
    assert_eq!(
        body_of_form(
            " ScaleHeight = 7\n ScaleMode = 0",
            &[area("F", None, 300, 200)]
        ),
        empty(&user([0.0, 0.0, 1.0, 2400.0 / 7.0], 0x43))
    );
    // An empty client area gives no unit, which the form refuses.
    assert_eq!(
        encode_with_areas(&form(lines), &[area("F", None, 0, 0)]),
        Err(FormError::Refused {
            control: "F".to_string(),
            property: "ScaleHeight".to_string(),
            value: "100".to_string(),
        })
    );
}

#[test]
fn the_client_area_of_a_user_scale_has_to_be_given() {
    let lines = " ScaleMode = 0\n ScaleWidth = 10";
    let missing = Err(FormError::MissingClientArea {
        control: "F".to_string(),
    });
    assert_eq!(encode_with_areas(&form(lines), &[]), missing);
    assert_eq!(
        encode_with_areas(&form(lines), &[area("F", Some(0), 1, 1), area("G", None, 1, 1)]),
        missing
    );
}

#[test]
fn another_mode_replaces_the_numbers_of_the_scale() {
    let lines = " ScaleHeight = 100\n ScaleLeft = 3\n ScaleMode = 3\n ScaleWidth = 200";
    assert_eq!(body_of_form(lines, &[]), empty(&[3, 0, 0x43, 0]));
    let lines = " ScaleHeight = 100\n ScaleWidth = 200";
    assert_eq!(body_of_form(lines, &[]), empty(&[1, 0, 0x42, 0]));
}

#[test]
fn a_scale_line_has_to_be_a_number_in_every_mode() {
    for name in ["ScaleLeft", "ScaleTop", "ScaleWidth", "ScaleHeight"] {
        for mode in [0, 1] {
            assert_eq!(
                encode_with_areas(&form(&format!(" {name} = x\n ScaleMode = {mode}")), &[]),
                Err(bad("F", name, "x")),
                "{name} {mode}"
            );
        }
    }
}

#[test]
fn controls_placed_in_a_user_scale() {
    // Two twips' worth of pixels: 30 twips a unit across, 24 down, counted from (10, 20).
    let lines = "Begin VB.PictureBox P\n ScaleHeight = 50\n ScaleLeft = 10\n ScaleMode = 0\n \
                 ScaleTop = 20\n ScaleWidth = 50\n TabIndex = 0\n Index = 2\n \
                 Left = 0\n Top = 0\n Width = 1500\n Height = 1200\n \
                 Begin VB.Frame B\n TabIndex = 1\n Left = 100.7\n Top = 100\n \
                 Width = -100\n Height = 100\n End\n \
                 Begin VB.Line Ln\n X1 = 11\n Y1 = 20\n X2 = 8\n Y2 = 22.5\n End\n End";
    // Placement lines are whole twips: 100 / 30 units past the left edge is 100 twips again.
    let mut frame = vec![5];
    frame.extend([100i16, 100, 100, 100].iter().flat_map(|n| n.to_le_bytes()));
    frame.extend([18, 1, 0]);
    // The end points of a line are in the units of the picture box.
    let mut line = vec![];
    for (code, twips) in [(3u8, 30i32), (4, 0), (5, -60), (6, 60)] {
        line.push(code);
        line.extend(twips.to_le_bytes());
    }
    let output = encode_with_areas(&form(lines), &[area("P", Some(2), 100, 100)]).unwrap();

    // The place in the array is also a property of a picture box.
    let mut picture = vec![2, 2, 0, 5];
    picture.extend([0i16, 0, 1500, 1200].iter().flat_map(|n| n.to_le_bytes()));
    picture.extend([18, 0, 0, 26]);
    picture.extend(user([10.0, 20.0, 30.0, 24.0], 0x43));
    let mut expected = record(1, Some(2), "P", 0, &picture);
    expected.push(1);
    expected.extend(record(2, None, "B", 3, &frame));
    expected.push(3);
    expected.extend(record(3, None, "Ln", 23, &line));
    expected.push(2);
    assert_eq!(body_of(&output), body_with(&[expected]));
}
