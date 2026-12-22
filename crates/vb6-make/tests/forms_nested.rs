//! Controls written inside a control that holds none.

mod form_support;

use form_support::*;
use vb6_formats::frm::parse_frm;
use vb6_make::forms::{encode_form, ClientArea};

/// A place off the origin: 2, 5 pixels in, 67 by 42 pixels.
const INNER: &str = "Left = 30\n Top = 60\n Width = 1000\n Height = 500";

fn block(class: &str, name: &str, place: &str, inside: &str) -> String {
    format!("Begin VB.{class} {name}\n {place}\n {inside}\n End")
}

fn bytes(place: [i16; 4]) -> Vec<u8> {
    place.iter().flat_map(|n| n.to_le_bytes()).collect()
}

fn button(id: u8, name: &str, place: [i16; 4], tab: u8) -> Vec<u8> {
    record(
        id,
        None,
        name,
        4,
        &[vec![4], bytes(place), vec![17, tab, 0]].concat(),
    )
}

fn label(id: u8, name: &str, place: [i16; 4], tab: u8) -> Vec<u8> {
    record(
        id,
        None,
        name,
        1,
        &[vec![5], bytes(place), vec![18, tab, 0]].concat(),
    )
}

/// `POSITION` as written, 8, 20 pixels in.
const OUTER: [i16; 4] = [120, 240, 1215, 495];

fn check(lines: &str, highest: u8, records: &[Vec<u8>]) {
    assert_eq!(
        encode(&form(lines)),
        program_data(highest, &body_with(records))
    );
}

#[test]
fn a_nested_control_moves_into_the_form_and_ahead_of_its_holder() {
    let inner = block("CommandButton", "Q", INNER, "");
    let lines = [
        block("Label", "A", INNER, ""),
        block("CommandButton", "P", POSITION, &inner),
    ]
    .join("\n");
    // Q moves by the place of P; so does the label read before P, which is drawn by
    // the form and therefore follows every window.
    check(
        &lines,
        3,
        &[
            button(3, "Q", [150, 300, 1005, 504], 2),
            button(2, "P", OUTER, 1),
            label(1, "A", [150, 300, 1005, 504], 0),
        ],
    );
}

#[test]
fn every_nested_control_moves_what_is_drawn_once_more() {
    let inner = [
        block("CommandButton", "Q", INNER, ""),
        block("CommandButton", "R", INNER, ""),
    ]
    .join("\n");
    let lines = [
        block("Label", "A", INNER, ""),
        block("CommandButton", "P", POSITION, &inner),
    ]
    .join("\n");
    check(
        &lines,
        4,
        &[
            button(3, "Q", [150, 300, 1005, 504], 2),
            button(4, "R", [150, 300, 1005, 504], 3),
            button(2, "P", OUTER, 1),
            label(1, "A", [270, 540, 1005, 504], 0),
        ],
    );
}

#[test]
fn after_a_drawn_holder_only_later_drawn_controls_move() {
    let inner = [
        block("CommandButton", "Q", INNER, ""),
        block("Label", "M", INNER, ""),
    ]
    .join("\n");
    let lines = [
        block("Label", "A", INNER, ""),
        block("Label", "P", POSITION, &inner),
    ]
    .join("\n");
    check(
        &lines,
        4,
        &[
            button(3, "Q", [30, 60, 1000, 500], 2),
            label(1, "A", [30, 60, 1000, 500], 0),
            label(2, "P", OUTER, 1),
            label(4, "M", [150, 300, 1005, 504], 3),
        ],
    );
}

#[test]
fn a_control_nested_twice_is_moved_by_both_holders() {
    let innermost = block("CommandButton", "C", INNER, "");
    let middle = block("CommandButton", "Q", INNER, &innermost);
    check(
        &block("CommandButton", "P", POSITION, &middle),
        3,
        &[
            button(3, "C", [180, 360, 1005, 504], 2),
            button(2, "Q", [150, 300, 1005, 504], 1),
            button(1, "P", OUTER, 0),
        ],
    );
}

#[test]
fn a_holder_at_the_origin_moves_nothing_but_goes_behind() {
    let inner = block("CommandButton", "Q", INNER, "");
    let at_origin = "Left = 0\n Top = 0\n Width = 1215\n Height = 495";
    check(
        &block("CommandButton", "P", at_origin, &inner),
        2,
        &[
            button(2, "Q", [30, 60, 1000, 500], 1),
            button(1, "P", [0, 0, 1215, 495], 0),
        ],
    );
}

#[test]
fn a_moved_timer_stores_its_new_place() {
    let inner = "Begin VB.Timer T\n Left = 120\n Top = 240\n End";
    check(
        &block("CommandButton", "P", POSITION, inner),
        2,
        &[
            record(2, None, "T", 11, &[7, 240, 0, 0, 0, 8, 224, 1, 0, 0]),
            button(1, "P", OUTER, 0),
        ],
    );
}

#[test]
fn a_moved_frame_takes_its_controls_along_unchanged() {
    let held = block("Label", "M", INNER, "");
    let inner = block("Frame", "Box", INNER, &held);
    let mut frame = record(
        2,
        None,
        "Box",
        3,
        &[vec![5], bytes([150, 300, 1005, 504]), vec![18, 1, 0]].concat(),
    );
    frame.push(1);
    frame.extend(label(3, "M", [30, 60, 1000, 500], 2));
    frame.push(2);
    check(
        &block("CommandButton", "P", POSITION, &inner),
        3,
        &[frame, button(1, "P", OUTER, 0)],
    );
}

#[test]
fn a_moved_control_is_aligned_to_the_form() {
    let inner = "Begin VB.PictureBox Box\n Align = 1\n Left = 300\n Top = 600\n \
                 Width = 900\n Height = 360\n End";
    let source = form(&block("CommandButton", "P", POSITION, inner));
    let mut environment = environment();
    environment.client_areas = vec![ClientArea {
        control: "F".to_string(),
        index: None,
        width: 300,
        height: 200,
    }];
    let output = encode_form(
        &parse_frm(&source).unwrap(),
        &identity(),
        &environment,
        &|_: &str| None,
    )
    .unwrap();
    // The box is now the form's, and takes the upper edge of its client area.
    let mut expected = text("Box");
    expected.push(0);
    expected.push(5);
    expected.extend(bytes([0, 0, 4500, 360]));
    assert_eq!(output.windows(expected.len()).filter(|w| *w == expected).count(), 1);
}

/// Ends whose upper left corner is at 30, 600 twips: 2, 50 pixels in.
const ENDS: &str = "X1 = 300\n Y1 = 600\n X2 = 30\n Y2 = 1000";

fn line(id: u8, name: &str, ends: [i32; 4]) -> Vec<u8> {
    let properties: Vec<u8> = (3u8..)
        .zip(ends)
        .flat_map(|(code, end)| [vec![code], end.to_le_bytes().to_vec()].concat())
        .collect();
    record(id, None, name, 23, &properties)
}

#[test]
fn a_line_holding_controls_is_placed_by_the_corner_of_its_ends() {
    let inner = block("Label", "M", INNER, "");
    check(
        &block("Line", "P", ENDS, &inner),
        2,
        &[
            line(1, "P", [300, 600, 30, 1000]),
            label(2, "M", [60, 660, 1005, 504], 0),
        ],
    );
}

#[test]
fn a_moved_line_keeps_its_ends_around_its_new_corner() {
    let inner = [
        block("Line", "Q", ENDS, ""),
        block("Line", "R", "", ""),
    ]
    .join("\n");
    // The label is 8, 20 pixels in; the first line moves once more when the second is read.
    check(
        &block("Label", "H", POSITION, &inner),
        3,
        &[
            label(1, "H", OUTER, 0),
            line(2, "Q", [540, 1080, 270, 1480]),
            line(3, "R", [120, 240, 120, 240]),
        ],
    );
}

/// The four numbers of a place too far out for two bytes each.
fn long(numbers: [i32; 4]) -> Vec<u8> {
    let mut out = i16::MIN.to_le_bytes().to_vec();
    out.extend(numbers.iter().flat_map(|n| n.to_le_bytes()));
    out
}

fn assert_once(output: &[u8], places: &[[i32; 4]]) {
    for place in places {
        let expected = long(*place);
        assert_eq!(
            output.windows(expected.len()).filter(|w| *w == expected).count(),
            1,
            "{place:?}"
        );
    }
}

#[test]
fn a_moved_window_starts_within_reach_and_what_is_drawn_has_no_bound() {
    // 33333 pixels across, past the furthest a window is made.
    let far = "Left = 500000\n Top = 60\n Width = 500000\n Height = 500";
    let inner = [
        block("CommandButton", "Q", far, ""),
        block("Label", "M", far, ""),
    ]
    .join("\n");
    let output = encode(&form(&block("CommandButton", "P", POSITION, &inner)));
    // The button is made at pixel 16383, 16383 wide, and moved 8 on; the label is
    // moved from pixel 33333.
    assert_once(
        &output,
        &[
            [245_865, 300, 245_745, 504],
            [500_115, 300, 499_995, 504],
        ],
    );
}

#[test]
fn a_window_is_made_within_reach_on_the_near_side_too() {
    let far = "Left = -500000\n Top = 60\n Width = 1000\n Height = 500000";
    let inner = block("CommandButton", "Q", far, "");
    let output = encode(&form(&block("CommandButton", "P", POSITION, &inner)));
    // Pixel -16384 and 8 on.
    assert_once(&output, &[[-245_640, 300, 1005, 196_596]]);
}

#[test]
fn a_holder_moves_what_it_holds_by_where_its_window_is() {
    let inner = [
        block("CommandButton", "Q", INNER, ""),
        block("Label", "M", INNER, ""),
    ]
    .join("\n");
    let place = "Left = 500000\n Top = 240\n Width = 1215\n Height = 495";
    let output = encode(&form(&block("CommandButton", "P", place, &inner)));
    // 2 pixels in and 16383 more.
    // 2 pixels in and 16383 more, for the button and for the label alike.
    let place = long([245_775, 300, 1005, 504]);
    assert_eq!(
        output.windows(place.len()).filter(|w| *w == place).count(),
        2
    );
}

#[test]
fn a_window_stops_at_each_move_no_further_than_it_can_be_moved() {
    let place = |left: i32| format!("Left = {left}\n Top = 60\n Width = 1000\n Height = 500");
    let (far, near) = (place(500_000), place(-500_000));
    // A is made at pixel -16384, B, C and R at 16383, and each holds the next.
    let r = block("CommandButton", "R", &far, "");
    let c = block("CommandButton", "C", &far, &r);
    let b = block("CommandButton", "B", &far, &c);
    let output = encode(&form(&block("CommandButton", "A", &near, &b)));
    // R moves by C to 32766, by B to 32767 and not to 49149, then by A back to 16383.
    // C is moved by B to 32766 and by A to 16382; B by A to -1.
    assert_once(
        &output,
        &[[245_730, 180, 1005, 504], [245_745, 240, 1005, 504]],
    );
    let expected: Vec<u8> = [-15_i16, 120, 1005, 504]
        .iter()
        .flat_map(|n| n.to_le_bytes())
        .collect();
    assert_eq!(
        output
            .windows(expected.len())
            .filter(|w| *w == expected)
            .count(),
        1
    );
}

#[test]
fn a_window_is_moved_no_further_on_the_near_side_or_downwards() {
    let far = "Left = -500000\n Top = 500000\n Width = 1000\n Height = 500";
    let r = block("CommandButton", "R", far, "");
    let c = block("CommandButton", "C", far, &r);
    let output = encode(&form(&block("CommandButton", "B", far, &c)));
    // C is moved by B to -32768; R by C to -32768 and by B no further. Downwards
    // C goes to pixel 32766 and R stops at 32767.
    let place = long([-491_520, 393_192, 1005, 504]);
    let lower = long([-491_520, 393_204, 1005, 504]);
    for expected in [place, lower] {
        assert_eq!(
            output
                .windows(expected.len())
                .filter(|w| *w == expected)
                .count(),
            1
        );
    }
}

#[test]
fn a_drawn_position_wraps_when_moved_past_its_numbers() {
    let far = "Left = 2000000000\n Top = 60\n Width = 1000\n Height = 500";
    let inner = block("Label", "B", far, "");
    let output = encode(&form(&block("Label", "A", far, &inner)));
    // Pixel 133333333 moved by as much again, in twips as a 32-bit number.
    assert_once(&output, &[[-294_967_306, 120, 1005, 504]]);
}

