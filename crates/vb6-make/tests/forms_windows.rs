//! The sizes of list and combo boxes, with and without their windows' say.

mod form_support;

use form_support::*;
use vb6_formats::frm::parse_frm;
use vb6_make::forms::{encode_form, FormError, ListWindow};

fn encode_with_windows(lines: &str, windows: &[ListWindow]) -> Result<Vec<u8>, FormError> {
    let mut environment = environment();
    environment.list_windows = windows.to_vec();
    encode_form(
        &parse_frm(&form(lines)).unwrap(),
        &identity(),
        &environment,
        &|_: &str| None,
    )
}

fn window(control: &str, height: i32, minimum_height: i32) -> ListWindow {
    ListWindow {
        control: control.to_string(),
        index: None,
        height,
        minimum_height,
    }
}

/// A control of `class` named `C` with these lines.
fn block(class: &str, lines: &str) -> String {
    format!("Begin VB.{class} C\n TabIndex = 0\n {lines}\n End")
}

fn twips(values: [i16; 4]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

/// The body of a form with one control: what is stored before its place, the place,
/// the tab index and what follows.
fn body(type_code: u8, before: &[u8], code: u8, place: [i16; 4], after: &[u8]) -> Vec<u8> {
    let properties = [before, &[code], &twips(place), after].concat();
    body_with(&[record(1, None, "C", type_code, &properties)])
}

fn stored(class: &str, lines: &str, windows: &[ListWindow]) -> Vec<u8> {
    let output = encode_with_windows(&block(class, lines), windows).unwrap();
    body_of(&output).to_vec()
}

// 15 twips per pixel across and 12 down.
const PLACE: &str = "Left = 100\n Top = 100\n Width = 1000\n Height = 700";
const AS_WRITTEN: [i16; 4] = [100, 100, 1000, 700];

#[test]
fn a_drop_down_combo_box_keeps_its_lines() {
    assert_eq!(
        stored("ComboBox", PLACE, &[]),
        body(7, &[], 5, AS_WRITTEN, &[19, 0, 0])
    );
    for style in [0, 2] {
        let lines = format!("{PLACE}\n Style = {style}");
        let before: &[u8] = if style == 0 { &[] } else { &[1, 2] };
        assert_eq!(
            stored("ComboBox", &lines, &[]),
            body(7, before, 5, AS_WRITTEN, &[19, 0, 0])
        );
    }
}

#[test]
fn boxes_without_a_height_have_that_of_their_class() {
    // 21 pixels for a combo box, 32 for the others.
    let cases: [(&str, u8, u8, u8, i16); 5] = [
        ("ComboBox", 7, 5, 19, 252),
        ("DriveListBox", 16, 4, 11, 384),
        ("DirListBox", 17, 4, 11, 384),
        ("ListBox", 8, 4, 17, 384),
        ("FileListBox", 18, 4, 11, 384),
    ];
    for (class, type_code, code, tab, height) in cases {
        let pixels = i32::from(height) / 12;
        let windows = [window("c", pixels, 0)];
        assert_eq!(
            stored(class, "Left = 1\n Top = 2", &windows),
            body(type_code, &[], code, [1, 2, 1200, height], &[tab, 0, 0]),
            "{class}"
        );
    }
}

#[test]
fn a_window_of_the_height_asked_for_changes_nothing() {
    // 700 twips are 58 pixels.
    for class in ["ListBox", "FileListBox"] {
        let (type_code, code, tab) = if class == "ListBox" {
            (8, 4, 17)
        } else {
            (18, 4, 11)
        };
        assert_eq!(
            stored(class, PLACE, &[window("C", 58, 0)]),
            body(type_code, &[], code, AS_WRITTEN, &[tab, 0, 0])
        );
    }
}

#[test]
fn a_window_of_another_height_changes_the_stored_height_only() {
    // 51 pixels of 12 twips; left, top and width stand for the window's pixels.
    let settled = [100, 100, 1000, 612];
    assert_eq!(
        stored("ListBox", PLACE, &[window("C", 51, 0)]),
        body(8, &[], 4, settled, &[17, 0, 0])
    );
    assert_eq!(
        stored("FileListBox", PLACE, &[window("C", 51, 0)]),
        body(18, &[], 4, settled, &[11, 0, 0])
    );
    let lines = format!("{PLACE}\n Style = 1");
    assert_eq!(
        stored("ComboBox", &lines, &[window("C", 51, 20)]),
        body(7, &[1, 1], 5, settled, &[19, 0, 0])
    );
    // -100 twips are -7 and -8 pixels.
    let lines = "Left = -100\n Top = -100\n Width = 1000\n Height = 700";
    assert_eq!(
        stored("ListBox", lines, &[window("C", 51, 0)]),
        body(8, &[], 4, [-100, -100, 1000, 612], &[17, 0, 0])
    );
}

#[test]
fn a_list_without_integral_height_keeps_its_lines() {
    let lines = format!("{PLACE}\n IntegralHeight = 0 'False");
    assert_eq!(
        stored("ListBox", &lines, &[]),
        body(8, &[], 4, AS_WRITTEN, &[17, 0, 0, 46, 0])
    );
}

#[test]
fn a_simple_combo_box_has_a_least_size() {
    // 26 pixels wide and, here, 20 high: 390 and 240 twips. The window agrees.
    let lines = "Left = 100\n Top = 100\n Width = 15\n Height = 12\n Style = 1";
    assert_eq!(
        stored("ComboBox", lines, &[window("C", 20, 20)]),
        body(7, &[1, 1], 5, [100, 100, 390, 240], &[19, 0, 0])
    );
}

#[test]
fn a_file_list_is_at_least_twenty_pixels_high() {
    let lines = "Left = 100\n Top = 100\n Width = 1000\n Height = 12";
    assert_eq!(
        stored("FileListBox", lines, &[window("C", 20, 0)]),
        body(18, &[], 4, [100, 100, 1000, 240], &[11, 0, 0])
    );
    assert_eq!(
        stored("FileListBox", lines, &[window("C", 30, 0)]),
        body(18, &[], 4, [100, 100, 1000, 360], &[11, 0, 0])
    );
}

#[test]
fn a_place_out_of_reach_of_a_window_is_brought_back() {
    // Positions stop at -16384 and 16383 pixels, sizes at 16383, sizes counted in
    // the vertical unit across as well.
    let lines = "Left = -300000\n Top = 300000\n Width = 300000\n Height = 300000";
    let longs: Vec<u8> = [-245_760i32, 196_596, 196_596, 196_596]
        .iter()
        .flat_map(|v| v.to_le_bytes())
        .collect();
    let properties = [&[4, 0, 0x80][..], &longs, &[17, 0, 0]].concat();
    assert_eq!(
        stored("ListBox", lines, &[window("C", 16383, 0)]),
        body_with(&[record(1, None, "C", 8, &properties)])
    );
}

#[test]
fn the_window_of_a_synced_box_has_to_be_given() {
    let missing = Err(FormError::MissingListWindow {
        control: "C".to_string(),
    });
    for (class, lines) in [
        ("ListBox", PLACE.to_string()),
        ("FileListBox", PLACE.to_string()),
        ("ComboBox", format!("{PLACE}\n Style = 1")),
    ] {
        assert_eq!(
            encode_with_windows(&block(class, &lines), &[]),
            missing,
            "{class}"
        );
    }
}

#[test]
fn a_window_belongs_to_one_element_of_a_control_array() {
    let lines = format!("Index = 2\n {PLACE}");
    let other = window("C", 51, 0);
    assert_eq!(
        encode_with_windows(&block("ListBox", &lines), std::slice::from_ref(&other)),
        Err(FormError::MissingListWindow {
            control: "C".to_string()
        })
    );
    let windows = [
        other.clone(),
        ListWindow {
            index: Some(2),
            height: 58,
            ..other
        },
    ];
    let properties = [&[1, 2, 0, 4][..], &twips(AS_WRITTEN), &[17, 0, 0]].concat();
    assert_eq!(
        stored("ListBox", &lines, &windows),
        body_with(&[record(1, Some(2), "C", 8, &properties)])
    );
}

#[test]
fn a_label_that_sizes_itself_keeps_its_lines() {
    let lines = format!("{PLACE}\n AutoSize = -1 'True\n Caption = \"a long caption\"");
    let properties = [
        &[1][..],
        &text("a long caption"),
        &[5],
        &twips(AS_WRITTEN),
        &[18, 0, 0, 24, 0xFF],
    ]
    .concat();
    assert_eq!(
        stored("Label", &lines, &[]),
        body_with(&[record(1, None, "C", 1, &properties)])
    );
}
