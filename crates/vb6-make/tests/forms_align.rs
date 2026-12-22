//! Controls aligned to a side of their form.

mod form_support;

use form_support::*;
use vb6_formats::frm::parse_frm;
use vb6_make::forms::{encode_form, ClientArea, FormError};

fn encode_in(source: &str, width: i32, height: i32) -> Vec<u8> {
    let mut environment = environment();
    environment.client_areas = vec![ClientArea {
        control: "f".to_string(),
        index: None,
        width,
        height,
    }];
    encode_form(
        &parse_frm(source).unwrap(),
        &identity(),
        &environment,
        &|_: &str| None,
    )
    .unwrap()
}

fn picture(name: &str, tab: u8, align: u8, place: [i32; 4]) -> String {
    let [left, top, width, height] = place;
    format!(
        "Begin VB.PictureBox {name}\n TabIndex = {tab}\n Align = {align}\n Left = {left}\n \
         Top = {top}\n Width = {width}\n Height = {height}\n End"
    )
}

/// The left, top, width and height each record of `output` named here stores.
fn places(output: &[u8], names: &[&str]) -> Vec<[i16; 4]> {
    names
        .iter()
        .map(|name| {
            let mut start = text(name);
            // The type of a picture box, then the codes of the values before the place.
            start.push(0);
            let at = output
                .windows(start.len())
                .position(|w| w == start)
                .unwrap()
                + start.len();
            // A picture box stores its place first.
            assert_eq!(output[at], 5, "{name}");
            let numbers = &output[at + 1..at + 9];
            std::array::from_fn(|i| i16::from_le_bytes([numbers[2 * i], numbers[2 * i + 1]]))
        })
        .collect()
}

#[test]
fn aligned_controls_fill_the_sides_of_the_client_area() {
    // A client area of 300 by 200 pixels of 15 by 12 twips.
    let lines = [
        picture("Second", 0, 1, [30, 600, 900, 240]),
        picture("First", 1, 1, [30, 0, 900, 360]),
        picture("Under", 2, 2, [0, 1800, 900, 480]),
        picture("West", 3, 3, [0, 700, 750, 900]),
        picture("East", 4, 4, [3000, 700, 600, 900]),
    ]
    .join("\n");
    let output = encode_in(&form(&lines), 300, 200);
    // 30 and 20 pixels on top, 40 at the bottom, 50 and 40 at the sides of the rest.
    assert_eq!(
        places(&output, &["First", "Second", "Under", "West", "East"]),
        [
            [0, 0, 4500, 360],
            [0, 360, 4500, 240],
            [0, 1920, 4500, 480],
            [0, 600, 750, 1320],
            [3900, 600, 600, 1320],
        ]
    );
}

#[test]
fn numbers_that_already_stand_for_the_windows_pixels_stay() {
    // 4507 twips are 300 pixels and 365 are 30: nothing is rounded.
    let lines = picture("P", 0, 1, [7, 5, 4507, 365]);
    assert_eq!(
        places(&encode_in(&form(&lines), 300, 200), &["P"]),
        [[7, 5, 4507, 365]]
    );
}

#[test]
fn a_minimized_form_and_unaligned_controls_move_nothing() {
    let lines = picture("P", 0, 1, [30, 600, 900, 240]);
    let minimized = form(&format!(" WindowState = 1\n{lines}"));
    let output = encode(&minimized);
    assert_eq!(places(&output, &["P"]), [[30, 600, 900, 240]]);
}

#[test]
fn the_client_area_of_the_form_has_to_be_given() {
    let lines = picture("P", 0, 1, [30, 600, 900, 240]);
    assert_eq!(
        encode_with(&form(&lines), &[]),
        Err(FormError::MissingClientArea {
            control: "F".to_string()
        })
    );
}

/// Two controls of one side at these places, the first created first.
fn pair(align: u8, a: [i32; 4], b: [i32; 4]) -> Vec<[i16; 4]> {
    let lines = [picture("A", 0, align, a), picture("B", 1, align, b)].join("\n");
    places(&encode_in(&form(&lines), 300, 200), &["A", "B"])
}

#[test]
fn at_the_same_edge_the_control_created_later_comes_first() {
    assert_eq!(
        pair(1, [0, 0, 900, 240], [0, 0, 900, 360]),
        [[0, 360, 4500, 240], [0, 0, 4500, 360]]
    );
    // Both end at 2400 twips.
    assert_eq!(
        pair(3, [300, 0, 750, 900], [300, 0, 600, 900]),
        [[600, 0, 750, 2400], [0, 0, 600, 2400]]
    );
    assert_eq!(
        pair(4, [3000, 0, 750, 900], [3150, 0, 600, 900]),
        [[3150, 0, 750, 2400], [3900, 0, 600, 2400]]
    );
}

#[test]
fn at_the_bottom_the_upper_edge_decides_a_tie() {
    // The same upper edge: the later one takes the lower place although it ends higher.
    assert_eq!(
        pair(2, [0, 1200, 900, 480], [0, 1200, 900, 240]),
        [[0, 1680, 4500, 480], [0, 2160, 4500, 240]]
    );
    // The same lower edge alone: the earlier one keeps the lower place.
    assert_eq!(
        pair(2, [0, 1200, 900, 480], [0, 1440, 900, 240]),
        [[0, 1920, 4500, 480], [0, 1680, 4500, 240]]
    );
}

#[test]
fn an_mdi_form_moves_its_aligned_controls_too() {
    let lines = picture("P", 0, 1, [30, 600, 900, 240]);
    let source = format!(
        "VERSION 5.00\nBegin VB.MDIForm F\n ClientLeft = 60\n ClientTop = 345\n \
         ClientWidth = 4680\n ClientHeight = 3090\n{lines}\nEnd\n"
    );
    assert_eq!(
        places(&encode_in(&source, 300, 200), &["P"]),
        [[0, 0, 4500, 240]]
    );
}
