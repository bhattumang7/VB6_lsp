//! Which blocks become controls, of what class, and how their names are numbered.

mod form_support;

use form_support::*;
use vb6_make::forms::{Environment, FormError};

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
        control(class, "P", "TabIndex = 0").replace("\n End", &format!("\n {}\n End", timer("T")))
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

/// The error for a menu inside the control `name` of the built-in type `class`.
fn menu_in(name: &str, class: &str) -> Result<Vec<u8>, FormError> {
    Err(FormError::MenuInControl {
        control: name.into(),
        class: format!("VB.{class}"),
    })
}

#[test]
fn a_menu_in_a_control_other_than_a_frame_is_refused() {
    for (class, name) in [
        ("PictureBox", "P"),
        ("Label", "L"),
        ("ComboBox", "C"),
        ("DriveListBox", "D"),
        ("DirListBox", "R"),
    ] {
        let holding = control(class, name, &menu("M", ""));
        for blocks in [
            vec![holding.clone()],
            vec![holding.clone(), menu("N", "")],
            vec![nested(1, &holding)],
        ] {
            assert_eq!(refused_load(&blocks), menu_in(name, class), "{blocks:?}");
        }
    }
}

#[test]
fn a_label_is_refused_however_it_is_sized() {
    for lines in ["AutoSize = 0", "AutoSize = -1"] {
        let label = control("Label", "L", &format!("{lines}\n {}", menu("M", "")));
        assert_eq!(refused_load(&[label]), menu_in("L", "Label"));
    }
}

#[test]
fn the_control_refused_is_the_nearest_one_around_the_menus_that_is_no_frame() {
    let frame = nested(1, &menu("M", ""));
    assert_eq!(
        refused_load(&[control("PictureBox", "P", &frame)]),
        menu_in("P", "PictureBox")
    );
    let label = control("Label", "L", &menu("M", ""));
    assert_eq!(
        refused_load(&[control("PictureBox", "P", &label)]),
        menu_in("L", "Label")
    );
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
    let blocks = [
        element("C", 0),
        nested(1, &menu("M", "")),
        menu("P", &items),
    ];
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
    let _ = encoded(&[
        element("C", 0),
        control("CommandButton", "C", "TabIndex = 1"),
    ]);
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
    assert_eq!(
        refused_load(&twice),
        Err(FormError::LoadNeverEnds("c".into()))
    );

    let thrice = [timer("T"), timer("T"), timer("T")];
    assert_eq!(
        refused_load(&thrice),
        Err(FormError::LoadNeverEnds("T".into()))
    );

    // The control written first may be inside another one.
    let held = format!("Begin VB.Frame G\n {}\n End", button_block("C"));
    assert_eq!(
        refused_load(&[held, button_block("C")]),
        Err(FormError::LoadNeverEnds("C".into()))
    );

    // A block that is left out loads nothing.
    let blocks = [
        element("A", 0),
        timer("T"),
        timer("T"),
        control("Label", "A", ""),
    ];
    assert_eq!(
        refused_load(&blocks),
        Err(FormError::LoadNeverEnds("T".into()))
    );
}

#[test]
fn a_control_without_a_window_written_twice_is_the_second_one_once_another_follows() {
    let written = |name: &str, lines: &str| control("Shape", name, lines);
    let repeated = [
        written("T", "BorderWidth = 5"),
        written("T", "BorderWidth = 7"),
        written("U", ""),
    ];
    let once = [written("T", "BorderWidth = 7"), written("U", "")];
    assert_eq!(encoded(&repeated), encoded(&once));
    // Also with a control that has a window between them.
    let between = [
        written("T", "BorderWidth = 5"),
        written("t", "BorderWidth = 7\n Shape = 1"),
        button_block("C"),
        written("U", ""),
    ];
    let once = [
        written("T", "BorderWidth = 7\n Shape = 1"),
        button_block("C"),
        written("U", ""),
    ];
    assert_eq!(encoded(&between), encoded(&once));
}

#[test]
fn each_reading_of_a_control_written_twice_takes_its_tab_index() {
    let label = |name: &str, tab: i16| control("Label", name, &format!("TabIndex = {tab}"));
    // The first reading keeps 0, so the second gets no number of its own, and
    // the free ones go to the second and to the button.
    let repeated = [label("A", 0), label("A", 0), label("B", 5)];
    let mut expected = encoded(&[label("A", 1), label("B", 0)]);
    // Two controls would leave B the number 0; three readings leave it 2.
    let tab = expected.len() - 5;
    assert_eq!(expected[tab - 1..=tab], [18, 0]);
    expected[tab] = 2;
    assert_eq!(encoded(&repeated), expected);
}

/// The record of `first` and `second`, two readings of one control, followed by
/// the control that lets the load end.
fn read_twice(class: &str, first: &str, second: &str) -> Result<Vec<u8>, FormError> {
    refused_load(&[
        control(class, "T", first),
        control(class, "T", second),
        plain("Shape", "U"),
    ])
}

fn read_once(class: &str, lines: &str) -> Vec<u8> {
    encoded(&[control(class, "T", lines), plain("Shape", "U")])
}

#[test]
fn what_only_the_first_of_two_readings_sets_is_lost() {
    for (class, first) in [
        (
            "Shape",
            "BorderWidth = 5\n FillColor = 255\n Visible = 0 'False",
        ),
        (
            "Label",
            "Caption = \"x\"\n Enabled = 0 'False\n Tag = \"t\"",
        ),
        ("Image", "Stretch = -1 'True\n Appearance = 0 'Flat"),
        // These two are set again, to their defaults, when no line sets them.
        ("Label", "OLEDropMode = 1"),
        ("Image", "OLEDragMode = 1\n OLEDropMode = 2"),
    ] {
        assert_eq!(
            read_twice(class, first, ""),
            Ok(read_once(class, "")),
            "{first}"
        );
    }
}

#[test]
fn a_line_read_again_keeps_nothing_of_its_first_reading() {
    let line = |lines: &str| format!("Begin VB.Line T\n {lines}\n End");
    let first = line("BorderWidth = 5\n X1 = 120\n DrawMode = 1");
    assert_eq!(
        refused_load(&[first, line(""), plain("Shape", "U")]),
        Ok(encoded(&[line(""), plain("Shape", "U")]))
    );
}

#[test]
fn a_data_member_and_a_drag_mode_outlive_the_second_reading() {
    for class in ["Label", "Image"] {
        for kept in ["DataMember = \"m\"", "DragMode = 1"] {
            assert_ne!(read_once(class, kept), read_once(class, ""), "{kept}");
            assert_eq!(read_twice(class, kept, ""), Ok(read_once(class, kept)));
        }
        // The second reading's own line replaces the first's.
        assert_eq!(
            read_twice(
                class,
                "DataMember = \"m\"\n DragMode = 1",
                "DataMember = \"n\""
            ),
            Ok(read_once(class, "DataMember = \"n\"\n DragMode = 1"))
        );
        assert_eq!(
            read_twice(class, "DragMode = 1", "DragMode = 0"),
            Ok(read_once(class, "DragMode = 0"))
        );
    }
    // Kept through a third reading that does not set it either.
    let thrice = [
        control("Label", "T", "DragMode = 1"),
        plain("Label", "T"),
        plain("Label", "T"),
        plain("Shape", "U"),
    ];
    assert_eq!(
        refused_load(&thrice),
        Ok(read_once("Label", "DragMode = 1"))
    );
}

#[test]
fn a_right_to_left_label_read_again_keeps_it_on_a_system_that_has_it() {
    let line = "RightToLeft = -1 'True";
    let system = Environment {
        right_to_left: true,
        ..environment()
    };
    let load = |blocks: &[String]| encode_on(&system, &form(&blocks.join("\n")), &[]);
    let once = load(&[control("Label", "T", line), plain("Shape", "U")]);
    let twice = load(&[
        control("Label", "T", line),
        plain("Label", "T"),
        plain("Shape", "U"),
    ]);
    assert_eq!(twice, once);
    // Without the support the line changes nothing, in either reading.
    assert_eq!(
        read_twice("Label", line, ""),
        Ok(read_once("Label", ""))
    );
}

#[test]
fn a_tab_index_that_only_the_first_reading_sets_stays_taken() {
    let label = |name: &str, lines: &str| control("Label", name, lines);
    let first_only = [
        label("A", "TabIndex = 0"),
        label("A", ""),
        label("B", "TabIndex = 5"),
    ];
    let both = [
        label("A", "TabIndex = 0"),
        label("A", "TabIndex = 0"),
        label("B", "TabIndex = 5"),
    ];
    assert_eq!(encoded(&first_only), encoded(&both));
}

#[test]
fn what_cannot_be_loaded_is_refused_in_a_reading_that_is_read_over() {
    let refused = |value: &str| {
        Err(FormError::Refused {
            control: "T".into(),
            property: "DragMode".into(),
            value: value.into(),
        })
    };
    assert_eq!(read_twice("Label", "DragMode = 7", ""), refused("7"));
    assert_eq!(
        read_twice("Label", "DragMode = 7", "DragMode = 1"),
        refused("7")
    );
    // Also inside another control.
    let held = format!(
        "Begin VB.Frame G\n {}\n {}\n {}\n End",
        control("Label", "T", "DragMode = 9"),
        plain("Label", "T"),
        plain("Shape", "U")
    );
    assert_eq!(refused_load(&[held]), refused("9"));
}

#[test]
fn a_control_written_twice_is_not_completed_by_one_with_a_window() {
    let blocks = [plain("Shape", "T"), plain("Shape", "T"), button_block("C")];
    assert_eq!(
        refused_load(&blocks),
        Err(FormError::LoadNeverEnds("T".into()))
    );
}

#[test]
#[should_panic(expected = "store the controls after G, which is written twice")]
fn controls_inside_one_written_twice_are_not_handled() {
    let empty = "Begin VB.Frame G\n End".to_string();
    let filled = format!("Begin VB.Frame G\n {}\n End", timer("T"));
    let _ = encoded(&[empty, filled]);
}

/// The record of a label at the usual place.
fn label_record(id: u8, name: &str, caption: &str, tab: u8) -> Vec<u8> {
    let mut properties = Vec::new();
    if !caption.is_empty() {
        properties.push(1);
        properties.extend(text(caption));
    }
    properties.push(5);
    properties.extend(POSITION_BYTES);
    properties.extend([18, tab, 0]);
    record(id, None, name, 1, &properties)
}

#[test]
fn a_control_written_again_after_others_without_a_window_replaces_them_all() {
    let label = |name: &str, lines: &str| control("Label", name, lines);
    let blocks = [
        label("T", "Caption = \"first\"\n TabIndex = 1"),
        label("M", "TabIndex = 0"),
        label("N", ""),
        label("t", "Caption = \"x\""),
        label("U", ""),
        button_block("B"),
    ];
    let output = encode(&form(&blocks.join("\n")));
    // The names of the lost controls keep their numbers, and the number one of them
    // took stays taken; the lost ones get none of the free numbers.
    assert_eq!(output[4], 5);
    let expected = body_with(&[
        button(5, "B", None, 4),
        label_record(1, "T", "x", 2),
        label_record(4, "U", "", 3),
    ]);
    assert_eq!(body_of(&output), expected);
}

#[test]
fn a_control_lost_to_a_second_writing_is_still_checked() {
    let blocks = [
        control("Shape", "T", ""),
        control("Shape", "M", "Bogus = 1"),
        control("Shape", "T", ""),
    ];
    assert_eq!(
        refused_load(&blocks),
        Err(FormError::UnknownProperty {
            control: "M".into(),
            property: "Bogus".into(),
        })
    );
}

#[test]
#[should_panic(expected = "load T, which repeats a name without being an array element")]
fn a_control_written_again_past_one_with_a_window_is_not_handled() {
    let _ = encoded(&[
        control("Shape", "T", ""),
        button_block("C"),
        control("Shape", "M", ""),
        control("Shape", "T", ""),
    ]);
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

#[test]
#[should_panic(expected = "load c, which repeats the index of an array element")]
fn two_elements_of_an_array_with_one_index_are_not_handled() {
    let _ = encoded(&[element("C", 0), element("c", 0)]);
}

#[test]
fn arrays_of_different_names_may_use_the_same_index() {
    let records = [button(1, "C", Some(0), 0), button(2, "D", Some(0), 1)];
    let blocks = [element("C", 0), element("D", 0)];
    assert_eq!(encoded(&blocks), program_data(2, &body_with(&records)));
}
