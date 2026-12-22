//! Which blocks become controls, of what class, and how their names are numbered.

mod form_support;

use form_support::*;
use vb6_make::forms::FormError;

const TIMER: [u8; 10] = [7, 120, 0, 0, 0, 8, 240, 0, 0, 0];

fn timer(name: &str) -> String {
    format!("Begin VB.Timer {name}\n Left = 120\n Top = 240\n End")
}

/// The record of a command button, with its array index if it has one.
fn button(number: u8, name: &str, index: Option<u8>, tab: u8) -> Vec<u8> {
    let mut properties = index.map_or_else(Vec::new, |i| vec![2, i, 0]);
    properties.push(4);
    properties.extend(POSITION_BYTES);
    properties.extend([17, tab, 0]);
    record(number, index.map(i16::from), name, 4, &properties)
}

fn element(name: &str, index: u8) -> String {
    control(
        "CommandButton",
        name,
        &format!("Index = {index}\n TabIndex = {index}"),
    )
}

fn encoded(blocks: &[String]) -> Vec<u8> {
    encode(&form(&blocks.join("\n")))
}

#[test]
fn a_block_with_the_name_of_an_array_of_another_class_is_left_out() {
    let blocks = [element("C", 0), control("Label", "c", ""), timer("T")];
    let records = [button(1, "C", Some(0), 0), record(2, None, "T", 11, &TIMER)];
    assert_eq!(encoded(&blocks), program_data(2, &body_with(&records)));
}

#[test]
fn the_blocks_inside_a_left_out_one_are_read_in_its_place() {
    let frame = format!("Begin VB.Frame C\n {}\n {}\n End", timer("T"), timer("U"));
    let blocks = [element("C", 0), frame, timer("V")];
    let records = [
        button(1, "C", Some(0), 0),
        record(2, None, "T", 11, &TIMER),
        record(3, None, "U", 11, &TIMER),
        record(4, None, "V", 11, &TIMER),
    ];
    assert_eq!(encoded(&blocks), program_data(4, &body_with(&records)));
}

#[test]
fn a_control_may_have_the_name_of_the_form() {
    let records = [record(1, None, "F", 11, &TIMER)];
    assert_eq!(
        encoded(&[timer("F")]),
        program_data(1, &body_with(&records))
    );
}

#[test]
fn a_type_that_does_not_exist_is_a_picture_box() {
    let inside = |class: &str| {
        control(class, "P", "TabIndex = 0")
            .replace("\n End", &format!("\n {}\n End", timer("T")))
    };
    let picture_box = encoded(&[inside("PictureBox")]);
    assert_eq!(encoded(&[inside("Grid")]), picture_box);
    let without_library = inside("PictureBox").replace("VB.PictureBox", "picturebox");
    assert_eq!(encoded(&[without_library]), picture_box);
}

#[test]
fn a_known_type_may_be_written_without_the_library() {
    let bare = element("C", 0).replace("VB.CommandButton", "CommandButton");
    let records = [button(1, "C", Some(0), 0)];
    assert_eq!(encoded(&[bare]), program_data(1, &body_with(&records)));
}

#[test]
fn a_type_that_does_not_exist_after_a_menu_is_a_menu() {
    let menu = "Begin VB.Menu M\n End".to_string();
    let other = |class: &str| format!("Begin VB.{class} N\n End");
    assert_eq!(
        encoded(&[menu.clone(), other("Grid")]),
        encoded(&[menu, other("Menu")])
    );
}

#[test]
fn an_array_keeps_the_spelling_of_its_first_element() {
    let blocks = [element("C", 0), element("c", 1)];
    let records = [button(1, "C", Some(0), 0), button(1, "C", Some(1), 1)];
    assert_eq!(encoded(&blocks), program_data(1, &body_with(&records)));
}

#[test]
fn with_an_unknown_type_an_array_keeps_the_spelling_of_its_last_element() {
    let other = "Begin VB.Grid G\n TabIndex = 2\n End".to_string();
    let picture_box = other.replace("Grid", "PictureBox");
    let blocks = |last: String| [element("C", 0), element("c", 1), last];
    let mut expected = encoded(&blocks(picture_box));
    // Both records of the array have the later spelling.
    let at: Vec<usize> = (0..expected.len() - 2)
        .filter(|&i| expected[i..i + 3] == [1, 0, b'C'])
        .map(|i| i + 2)
        .collect();
    assert_eq!(at.len(), 2);
    for i in at {
        expected[i] = b'c';
    }
    assert_eq!(encoded(&blocks(other)), expected);
}

/// `inner` inside `frames` frames.
fn nested(frames: usize, inner: &str) -> String {
    (0..frames).rev().fold(inner.to_string(), |inner, i| {
        format!("Begin VB.Frame B{i}\n TabIndex = {i}\n {POSITION}\n {inner}\n End")
    })
}

#[test]
fn a_block_inside_more_than_twenty_four_containers_is_left_out() {
    let kept = encoded(&[nested(23, &timer("T"))]);
    assert_eq!(kept[4], 24);
    assert!(kept.windows(TIMER.len()).any(|w| w == TIMER));

    let without = encoded(&[nested(24, "")]);
    let left_out = encoded(&[nested(24, &timer("T"))]);
    // The name still has its number.
    let mut expected = without;
    expected[4] = 25;
    assert_eq!(left_out, expected);
}

#[test]
fn with_an_unknown_type_a_left_out_block_has_no_number() {
    let other = "Begin VB.Grid G\n TabIndex = 24\n End".to_string();
    let without = encoded(&[nested(24, ""), other.clone()]);
    assert_eq!(without[4], 25);
    assert_eq!(encoded(&[nested(24, &timer("T")), other]), without);
}

#[test]
fn a_block_other_than_a_menu_after_a_menu_is_left_out() {
    let menu = "Begin VB.Menu M\n End".to_string();
    let mut expected = encoded(std::slice::from_ref(&menu));
    expected[4] = 2;
    assert_eq!(encoded(&[menu.clone(), timer("T")]), expected);

    let inside = format!("Begin VB.Menu M\n {}\n End", timer("T"));
    assert_eq!(encoded(&[inside]), expected);
}

#[test]
#[should_panic(expected = "link the menus around B0, a control written after a menu")]
fn a_control_holding_blocks_after_a_menu_is_not_handled() {
    let _ = encoded(&["Begin VB.Menu M\n End".into(), nested(1, &timer("T"))]);
}

#[test]
#[should_panic(expected = "link the menus around the left out C")]
fn a_left_out_block_among_the_menus_is_not_handled() {
    let _ = encoded(&[element("C", 0), "Begin VB.Menu C\n End".into()]);
}

#[test]
#[should_panic(expected = "link the menus around N, which is nested too deeply to load")]
fn a_menu_nested_too_deeply_is_not_handled() {
    let menus = (0..24).rev().fold("Begin VB.Menu N\n End".to_string(), |inner, i| {
        format!("Begin VB.Menu M{i}\n {inner}\n End")
    });
    let _ = encoded(&[menus]);
}

#[test]
#[should_panic(expected = "load C, which repeats a name without being an array element")]
fn a_repeated_name_without_an_index_is_not_handled() {
    let _ = encoded(&[element("C", 0), control("CommandButton", "C", "TabIndex = 1")]);
}

#[test]
#[should_panic(expected = "store the name of the control whose name C of another class repeats")]
fn a_name_repeated_after_a_single_control_is_not_handled_with_an_unknown_type() {
    let holder = control("CommandButton", "C", "Index = -1\n TabIndex = 0");
    let _ = encoded(&[holder, control("Grid", "C", "TabIndex = 1")]);
}

fn button_block(name: &str) -> String {
    control("CommandButton", name, "TabIndex = 0")
}

fn refused_load(blocks: &[String]) -> Result<Vec<u8>, FormError> {
    encode_with(&form(&blocks.join("\n")), &[])
}

#[test]
fn the_last_control_written_again_never_finishes_loading() {
    let twice = [button_block("C"), button_block("c")];
    assert_eq!(refused_load(&twice), Err(FormError::LoadNeverEnds("c".into())));

    let thrice = [timer("T"), timer("T"), timer("T")];
    assert_eq!(refused_load(&thrice), Err(FormError::LoadNeverEnds("T".into())));

    // The control written first may be inside another one.
    let held = format!("Begin VB.Frame G\n {}\n End", button_block("C"));
    assert_eq!(
        refused_load(&[held, button_block("C")]),
        Err(FormError::LoadNeverEnds("C".into()))
    );

    // A block that is left out loads nothing.
    let blocks = [element("A", 0), timer("T"), timer("T"), control("Label", "A", "")];
    assert_eq!(refused_load(&blocks), Err(FormError::LoadNeverEnds("T".into())));
}

#[test]
#[should_panic(expected = "store the controls after T, which is written twice")]
fn controls_after_one_written_twice_are_not_handled() {
    let _ = encoded(&[timer("T"), timer("T"), timer("U")]);
}

#[test]
#[should_panic(expected = "store the controls after G, which is written twice")]
fn controls_inside_one_written_twice_are_not_handled() {
    let empty = "Begin VB.Frame G\n End".to_string();
    let filled = format!("Begin VB.Frame G\n {}\n End", timer("T"));
    let _ = encoded(&[empty, filled]);
}

#[test]
#[should_panic(expected = "load T, which repeats a name without being an array element")]
fn an_earlier_control_written_again_is_not_handled() {
    let _ = encoded(&[timer("T"), timer("U"), timer("T")]);
}

