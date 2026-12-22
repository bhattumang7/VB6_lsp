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

fn menu(name: &str, inner: &str) -> String {
    format!("Begin VB.Menu {name}\n {inner}\n End")
}

/// The record of a menu with no lines, with or without a submenu.
fn menu_record(number: u8, name: &str, submenu: bool) -> Vec<u8> {
    let mut properties = [vec![3], text("")].concat();
    if submenu {
        properties.extend([7, 0xFF]);
    }
    record(number, None, name, 19, &properties)
}

/// The form of `controls` alone, numbering up to `highest`, with these menu
/// records and marks after the controls.
fn with_menu_list(controls: &[String], highest: u8, menus: &[u8]) -> Vec<u8> {
    let without = encoded(controls);
    let body = body_of(&without);
    let body = [&body[..body.len() - 1], &[5], menus, &[4]].concat();
    program_data(highest, &body)
}

#[test]
fn the_menus_of_a_frame_are_the_menus_of_the_form() {
    let sub_menu = menu("M", &menu("S", ""));
    let inside = format!("{sub_menu}\n {}\n {}", timer("T"), menu("N", ""));
    let blocks = [nested(1, &inside), menu("Z", ""), timer("U")];
    let menus = [
        menu_record(2, "M", true),
        vec![2],
        menu_record(3, "S", false),
        vec![3, 2],
        menu_record(5, "N", false),
        vec![3],
    ]
    .concat();
    assert_eq!(
        encoded(&blocks),
        with_menu_list(&[nested(1, "")], 7, &menus)
    );
}

#[test]
fn a_menu_in_frames_follows_the_controls_written_before_it() {
    let inside = format!("{}\n {}", timer("T"), menu("M", ""));
    let menus = [menu_record(4, "M", false), vec![3]].concat();
    assert_eq!(
        encoded(&[nested(2, &inside)]),
        with_menu_list(&[nested(2, &timer("T"))], 4, &menus)
    );
}

#[test]
#[should_panic(expected = "store the menu inside P")]
fn a_menu_in_a_picture_box_is_not_handled() {
    let _ = encoded(&[control("PictureBox", "P", &menu("M", ""))]);
}

#[test]
#[should_panic(expected = "store the menu inside P")]
fn a_menu_in_a_frame_in_a_picture_box_is_not_handled() {
    let frame = nested(1, &menu("M", ""));
    let _ = encoded(&[control("PictureBox", "P", &frame)]);
}

#[test]
fn a_menu_left_out_before_any_menu_is_loaded_changes_nothing() {
    assert_eq!(
        encoded(&[element("C", 0), menu("C", "")]),
        encoded(&[element("C", 0)])
    );
}

#[test]
fn a_menu_left_out_ahead_of_the_other_items_changes_nothing() {
    let items = format!("{}\n {}", menu("C", ""), menu("X", ""));
    let menus = [
        menu_record(2, "P", true),
        vec![2],
        menu_record(3, "X", false),
        vec![3, 3],
    ]
    .concat();
    assert_eq!(
        encoded(&[element("C", 0), menu("P", &items)]),
        with_menu_list(&[element("C", 0)], 3, &menus)
    );
    // As the only item, it leaves its menu without a submenu.
    let menus = [menu_record(2, "P", false), vec![3]].concat();
    assert_eq!(
        encoded(&[element("C", 0), menu("P", &menu("C", ""))]),
        with_menu_list(&[element("C", 0)], 2, &menus)
    );
}

#[test]
fn a_menu_left_out_after_an_item_makes_a_load_that_never_ends() {
    let items = format!("{}\n {}", menu("X", ""), menu("C", ""));
    assert_eq!(
        refused_load(&[element("C", 0), menu("P", &items)]),
        Err(FormError::LoadNeverEnds("C".into()))
    );
}

#[test]
fn below_a_menu_that_is_not_stored_a_left_out_item_changes_nothing() {
    let items = format!("{}\n {}", menu("X", ""), menu("C", ""));
    let blocks = [element("C", 0), nested(1, &menu("M", "")), menu("P", &items)];
    let menus = [menu_record(3, "M", false), vec![3]].concat();
    assert_eq!(
        encoded(&blocks),
        with_menu_list(&[element("C", 0), nested(1, "")], 5, &menus)
    );
}

#[test]
#[should_panic(expected = "link the menus around C, which is left out among controls")]
fn a_menu_left_out_of_the_form_after_a_menu_is_not_handled() {
    let _ = encoded(&[element("C", 0), menu("M", ""), menu("C", "")]);
}

#[test]
#[should_panic(expected = "link the menus around the left out C")]
fn a_left_out_block_that_holds_a_menu_is_not_handled() {
    let _ = encoded(&[element("C", 0), menu("C", &menu("S", ""))]);
}

#[test]
fn a_menu_nested_too_deeply_is_left_out() {
    let deep = |inner: &str| {
        (0..24)
            .rev()
            .fold(inner.to_string(), |inner, i| menu(&format!("M{i}"), &inner))
    };
    let mut expected = encoded(&[deep("")]);
    expected[4] = 25;
    assert_eq!(encoded(&[deep(&menu("N", ""))]), expected);
}

#[test]
#[should_panic(expected = "load C, which repeats a name without being an array element")]
fn a_repeated_name_without_an_index_is_not_handled() {
    let _ = encoded(&[element("C", 0), control("CommandButton", "C", "TabIndex = 1")]);
}

#[test]
fn a_single_control_whose_name_another_class_repeats_has_no_name_left() {
    for (holder, repeat) in [
        ("Index = -1\n TabIndex = 0", "Grid"),
        ("TabIndex = 0", "Label"),
    ] {
        let holder = control("CommandButton", "C", holder);
        assert_eq!(
            refused_load(&[holder, control(repeat, "c", "TabIndex = 1")]),
            Err(FormError::NameLost("c".into())),
            "{repeat}"
        );
    }
}

#[test]
fn the_name_of_a_left_out_block_is_free_to_a_control_of_another_class() {
    let blocks = [menu("M", ""), timer("T"), menu("T", "")];
    let menus = [
        menu_record(1, "M", false),
        vec![2],
        menu_record(2, "T", false),
        vec![3],
    ]
    .concat();
    assert_eq!(encoded(&blocks), with_menu_list(&[], 2, &menus));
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


fn plain(class: &str, name: &str) -> String {
    control(class, name, "")
}

#[test]
fn a_window_loaded_twice_after_another_window_leaves_the_result_to_handles() {
    for first in ["CommandButton", "Frame", "PictureBox", "TextBox"] {
        let blocks = [
            plain(first, "A"),
            plain("CommandButton", "C"),
            plain("CommandButton", "B"),
            plain("CommandButton", "c"),
        ];
        assert_eq!(
            refused_load(&blocks),
            Err(FormError::HandleDependent("c".into())),
            "{first}"
        );
    }
}

#[test]
fn a_last_window_written_twice_and_followed_leaves_the_result_to_handles() {
    let blocks = [
        plain("CommandButton", "A"),
        plain("CommandButton", "C"),
        plain("CommandButton", "C"),
        timer("T"),
    ];
    assert_eq!(
        refused_load(&blocks),
        Err(FormError::HandleDependent("C".into()))
    );
}

#[test]
fn a_last_window_written_twice_after_another_never_finishes_loading() {
    let blocks = [
        plain("CommandButton", "A"),
        plain("CommandButton", "C"),
        plain("CommandButton", "C"),
    ];
    assert_eq!(
        refused_load(&blocks),
        Err(FormError::LoadNeverEnds("C".into()))
    );
}

#[test]
#[should_panic(expected = "load C, which repeats a name without being an array element")]
fn the_first_window_written_again_later_is_not_handled() {
    let _ = encoded(&[
        timer("T"),
        plain("CommandButton", "C"),
        plain("CommandButton", "B"),
        plain("CommandButton", "C"),
    ]);
}

#[test]
#[should_panic(expected = "load C, which repeats a name without being an array element")]
fn a_control_without_a_window_written_again_later_is_not_handled() {
    let _ = encoded(&[
        plain("CommandButton", "A"),
        plain("Label", "C"),
        plain("CommandButton", "B"),
        plain("Label", "C"),
    ]);
}
