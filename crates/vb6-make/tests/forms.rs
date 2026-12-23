//! Whole-output tests of the compiled form data: every expected byte is written out.

mod form_support;

use form_support::*;
use vb6_formats::frm::parse_frm;
use vb6_formats::frx::{FrxError, FrxValue, PropKind};
use vb6_make::forms::{encode_form, Axis, FormError, FormWindow, ListWindow, Scale};

#[test]
fn empty_form() {
    let source =
        form(" Caption = \"Hi\"\n LinkTopic = \"F\"\n ScaleHeight = 3090\n StartUpPosition = 3");
    let mut properties = vec![1];
    properties.extend(text("Hi"));
    properties.extend(SCALE);
    properties.push(36);
    properties.extend(text("F"));
    properties.extend(CLIENT);
    properties.extend([70, 3]);
    let mut body = record(0, None, "F", 13, &properties);
    body.push(4);
    assert_eq!(encode(&source), program_data(0, &body));
}

#[test]
fn whole_header_and_record_bytes() {
    let mut expected = vec![0xFF, 0xCC, 0x31, 0x00, 0x00];
    expected.extend([[0x11u8; 16], [0x22; 16]].concat());
    expected.extend([
        0x3A, 0x4F, 0xAD, 0x33, 0x99, 0x66, 0xCF, 0x11, 0xB7, 0x0C, 0x00, 0xAA, 0x00, 0x60, 0xD3,
        0x93,
    ]);
    expected.extend([0; 36]);
    expected.extend([38, 0, 0, 0]);
    expected.extend([33, 0, 0, 0, 0, 1, 0, b'F', 0, 13]);
    expected.extend(SCALE);
    expected.extend(CLIENT);
    expected.extend([0xFF, 4]);
    assert_eq!(encode(&form("")), expected);
}

#[test]
fn the_third_identifier_is_that_of_the_root_class() {
    let output = encode(
        "VERSION 5.00\nBegin VB.MDIForm F\n ClientLeft = 60\n ClientTop = 345\n \
         ClientWidth = 4680\n ClientHeight = 3090\nEnd\n",
    );
    assert_eq!(output[5..21], [0x11; 16]);
    assert_eq!(output[21..37], [0x22; 16]);
    assert_eq!(output[37..53], class_identifier(0x33AD_4F72));
    assert_eq!(output[53..89], [0; 36]);
}

#[test]
fn mdi_child_sets_the_header_bit_and_stores_the_property() {
    let output = encode(&form(" MDIChild = -1 'True"));
    assert_eq!(output[..5], [0xFF, 0xCC, 0x31, 0x80, 0]);
    let mut body = form_record(&[], &[48, 0xFF]);
    body.push(4);
    assert_eq!(body_of(&output), body);
}

#[test]
fn values_equal_to_the_default_are_left_out() {
    let lines = " Appearance = 1\n BackColor = &H8000000F&\n BorderStyle = 2\n \
                 Visible = -1\n Caption = \"\"\n Tag = \"\"\n MaxButton = -1";
    let mut body = form_record(&[], &[]);
    body.push(4);
    assert_eq!(body_of(&encode(&form(lines))), body);
}

#[test]
fn every_scalar_kind() {
    let lines = " BackColor = &H00C0E0FF&\n DrawWidth = 3\n Tag = \"a\u{e9}\"\n \
                 HelpContextID = 70000\n MaxButton = 0 'False\n BorderStyle = 1 'Fixed Single";
    let mut before = vec![3, 0xFF, 0xE0, 0xC0, 0x00];
    before.extend(SCALE);
    // Table order: draw width, border style, max button, tag, help id, client area.
    before.extend([28, 3, 0]);
    before.extend([34, 1]);
    before.extend([38, 0]);
    before.extend([47, 2, 0, b'a', 0, 0xE9, 0]);
    before.extend([51, 0x70, 0x11, 1, 0]);
    before.extend(CLIENT);
    let mut body = record(0, None, "F", 13, &before);
    body.push(4);
    assert_eq!(body_of(&encode(&form(lines))), body);
}

#[test]
fn children_are_nested_and_windowless_ones_come_last() {
    let inner = control("CommandButton", "Go", "TabIndex = 1");
    let lines = [
        control("Label", "L", "TabIndex = 0"),
        format!("Begin VB.Frame Box\n TabIndex = 2\n {POSITION}\n {inner}\n End"),
    ]
    .join("\n");

    let props = |tab: [u8; 3]| [vec![5], POSITION_BYTES.to_vec(), tab.to_vec()].concat();
    let label = record(1, None, "L", 1, &props([18, 0, 0]));
    let mut frame = record(2, None, "Box", 3, &props([18, 2, 0]));
    let button = record(
        3,
        None,
        "Go",
        4,
        &[vec![4], POSITION_BYTES.to_vec(), vec![17, 1, 0]].concat(),
    );
    frame.push(1);
    frame.extend(button);
    frame.push(2);

    assert_eq!(
        encode(&form(&lines)),
        program_data(3, &body_with(&[frame, label]))
    );
}

#[test]
fn a_control_array_shares_its_number_and_stores_its_index() {
    let lines = [
        "Begin VB.Timer T\n Left = 120\n Top = 240\n End".to_string(),
        control("CommandButton", "C", "Index = 0\n TabIndex = 0"),
        control("CommandButton", "c", "Index = 1\n TabIndex = 1"),
    ]
    .join("\n");
    let timer = record(1, None, "T", 11, &[7, 120, 0, 0, 0, 8, 240, 0, 0, 0]);
    let element = |name: &str, i: u8| {
        let properties = [vec![2, i, 0, 4], POSITION_BYTES.to_vec(), vec![17, i, 0]].concat();
        record(2, Some(i.into()), name, 4, &properties)
    };
    let expected = program_data(2, &body_with(&[timer, element("C", 0), element("C", 1)]));
    assert_eq!(encode(&form(&lines)), expected);
}

#[test]
fn positions_outside_a_short_take_four_longs() {
    let lines = "Begin VB.Frame B\n TabIndex = 0\n Left = -32768\n Top = 1\n Width = 2\n \
                 Height = 32767\n End";
    let mut properties = vec![5, 0x00, 0x80];
    for v in [-32768i32, 1, 2, 32767] {
        properties.extend(v.to_le_bytes());
    }
    properties.extend([18, 0, 0]);
    let expected = body_with(&[record(1, None, "B", 3, &properties)]);
    assert_eq!(body_of(&encode(&form(lines))), expected);

    let lines = lines.replace("-32768", "-32767");
    let properties = [5, 0x01, 0x80, 1, 0, 2, 0, 0xFF, 0x7F, 18, 0, 0];
    let expected = body_with(&[record(1, None, "B", 3, &properties)]);
    assert_eq!(body_of(&encode(&form(&lines))), expected);
}

#[test]
fn a_pixel_scaled_container_converts_its_children() {
    let lines = "Begin VB.PictureBox P\n ScaleMode = 3\n FontTransparent = 0\n TabIndex = 0\n \
                 Left = 1\n Top = 2\n Width = 3\n Height = 4\n \
                 Begin VB.Line Ln\n X1 = 8\n Y1 = 8.5\n X2 = -2\n Y2 = 100\n End\n End";
    // The picture box sits on the form, so its own position is in twips.
    let picture = [5, 1, 0, 2, 0, 3, 0, 4, 0, 18, 0, 0, 26, 3, 0, 0x41, 0];
    let mut line = vec![3];
    line.extend(120i32.to_le_bytes());
    line.push(4);
    line.extend(102i32.to_le_bytes());
    line.push(5);
    line.extend((-30i32).to_le_bytes());
    line.push(6);
    line.extend(1200i32.to_le_bytes());
    let mut expected = record(1, None, "P", 0, &picture);
    expected.push(1);
    expected.extend(record(2, None, "Ln", 23, &line));
    expected.push(2);
    assert_eq!(body_of(&encode(&form(lines))), body_with(&[expected]));
}

#[test]
fn placement_lines_stay_twips_in_a_scaled_container() {
    let lines = format!(
        " ScaleMode = 2\n{}",
        "Begin VB.Frame B\n TabIndex = 0\n Left = 1\n Top = 2\n Width = 3\n Height = 4\n End"
    );
    let mut body = record(
        0,
        None,
        "F",
        13,
        &[&[25, 2, 0, 0x42, 0][..], &CLIENT].concat(),
    );
    body.push(1);
    body.extend(record(
        1,
        None,
        "B",
        3,
        &[5, 1, 0, 2, 0, 3, 0, 4, 0, 18, 0, 0],
    ));
    body.extend([2, 4]);
    assert_eq!(body_of(&encode(&form(&lines))), body);
}

#[test]
fn a_scaled_container_drops_the_fraction_that_a_twips_container_rounds() {
    let inner = "Begin VB.Frame B\n TabIndex = 0\n Left = 1.5\n Top = 2.7\n \
                 Width = 3.5\n Height = 4.4\n End\n \
                 Begin VB.Timer T\n Left = 7.9\n Top = 8.5\n End";
    let frame = |v: [i16; 4]| {
        let mut p = vec![5];
        p.extend(v.iter().flat_map(|n| n.to_le_bytes()));
        p.extend([18, 0, 0]);
        record(1, None, "B", 3, &p)
    };
    let timer = |x: u8, y: u8| record(2, None, "T", 11, &[7, x, 0, 0, 0, 8, y, 0, 0, 0]);

    // The frame has a window, so it comes before the timer. In twips the number is rounded.
    let expected = body_with(&[frame([2, 3, 4, 4]), timer(8, 8)]);
    assert_eq!(body_of(&encode(&form(inner))), expected);

    // In pixels the fraction is dropped.
    let mut body = record(
        0,
        None,
        "F",
        13,
        &[&[25, 3, 0, 0x43, 0][..], &CLIENT].concat(),
    );
    body.push(1);
    body.extend(frame([1, 2, 3, 4]));
    body.push(3);
    body.extend(timer(7, 8));
    body.extend([2, 4]);
    let lines = format!(" ScaleMode = 3\n{inner}");
    assert_eq!(body_of(&encode(&form(&lines))), body);
}

#[test]
fn a_size_that_rounds_to_zero_is_taken_in_twips() {
    let inner = "Begin VB.Frame B\n TabIndex = 0\n Left = -1.5\n Top = -2.5\n \
                 Width = -0.4\n Height = -0.5\n End";
    let mut properties = vec![5];
    properties.extend([-2i16, -2, 0, 0].iter().flat_map(|n| n.to_le_bytes()));
    properties.extend([18, 0, 0]);
    let expected = body_with(&[record(1, None, "B", 3, &properties)]);
    assert_eq!(body_of(&encode(&form(inner))), expected);
}

#[test]
fn positions_keep_their_sign_and_sizes_lose_it_in_units_of_the_container() {
    let pixels = Scale::Pixels { x: 15.0, y: 12.0 };
    assert_eq!(pixels.position(Axis::Horizontal, -31.9), -31);
    assert_eq!(pixels.size(Axis::Horizontal, -31.9), Some(31));
    assert_eq!(pixels.position(Axis::Vertical, 25.5), 25);
    assert_eq!(pixels.size(Axis::Vertical, -0.9), Some(0));
    assert_eq!(Scale::TWIPS.size(Axis::Vertical, -0.6), None);

    // Every whole number of twips comes back from the units of each fixed scale.
    for mode in 1..=7 {
        let scale = Scale::of_mode(mode, &environment()).unwrap();
        for n in -20_000..=20_000 {
            let value = n as f32;
            for axis in [Axis::Horizontal, Axis::Vertical] {
                assert_eq!(scale.position(axis, value), n, "mode {mode}");
                let size = (mode != 1 || n >= 0).then_some(n.abs());
                assert_eq!(scale.size(axis, value), size, "mode {mode}");
            }
        }
    }
}

#[test]
fn numbers_too_large_for_the_units_of_the_container() {
    // Ties go to even in twips.
    assert_eq!(Scale::TWIPS.position(Axis::Horizontal, 2.5), 2);
    assert_eq!(Scale::TWIPS.position(Axis::Horizontal, 3.5), 4);
    assert_eq!(Scale::TWIPS.position(Axis::Vertical, 3e9), i32::MIN);
    assert_eq!(Scale::TWIPS.size(Axis::Vertical, 3e9), None);
    // Only the low 32 bits of the whole number reach a scaled container.
    let points = Scale::of_mode(2, &environment()).unwrap();
    assert_eq!(points.position(Axis::Horizontal, 4_294_967_296.0), 0);
}

#[test]
fn a_control_without_a_size_gets_that_of_its_class() {
    // Class, type byte, code of the position, code of the tab index, size in twips.
    let cases: [(&str, u8, u8, u8, i16, i16); 4] = [
        ("Frame", 3, 5, 18, 1200, 384),
        ("CommandButton", 4, 4, 17, 1200, 384),
        ("HScrollBar", 9, 2, 9, 1575, 228),
        ("VScrollBar", 10, 2, 9, 255, 1080),
    ];
    for (class, type_code, code, tab, width, height) in cases {
        let source = form(&format!(
            "Begin VB.{class} C\n TabIndex = 0\n Left = 1\n Top = 2\n End"
        ));
        let mut properties = vec![code, 1, 0, 2, 0];
        properties.extend(width.to_le_bytes());
        properties.extend(height.to_le_bytes());
        properties.extend([tab, 0, 0]);
        let expected = body_with(&[record(1, None, "C", type_code, &properties)]);
        assert_eq!(body_of(&encode(&source)), expected, "{class}");
    }
}

#[test]
fn a_data_control_without_a_size() {
    let lines = "Begin VB.Data D\n Connect = \"A\"\n DatabaseName = \"\"\n Exclusive = 0\n \
                 ReadOnly = 0\n RecordSource = \"\"\n Options = 0\n RecordsetType = 1\n \
                 DefaultType = 2\n DefaultCursorType = 0\n Left = 1\n Top = 2\n End";
    let mut properties = vec![2, 1, 0, 2, 0, 0x74, 4, 0xC0, 0];
    properties.extend([18, 1, 0, b'A', 0, 19, 0, 0, 22, 0, 23, 0, 24, 0, 0]);
    properties.extend([27, 0, 0, 37, 1, 44, 2, 45, 0]);
    let expected = body_with(&[record(1, None, "D", 37, &properties)]);
    assert_eq!(body_of(&encode(&form(lines))), expected);
}

#[test]
fn the_fixed_scales() {
    let environment = environment();
    let at = |mode| Scale::of_mode(mode, &environment).map(|s| (s.x(2.0), s.y(2.0)));
    assert_eq!(
        (0..9).map(at).collect::<Vec<_>>(),
        [
            None,
            Some((2, 2)),
            Some((40, 40)),
            Some((30, 24)),
            Some((240, 480)),
            Some((2880, 2880)),
            Some((113, 113)),
            Some((1134, 1134)),
            None,
        ]
    );
    // Halves go to the even neighbour.
    assert_eq!((Scale::TWIPS.x(2.5), Scale::TWIPS.y(3.5)), (2, 4));
}

#[test]
fn menus_follow_the_controls() {
    let lines = [
        "Begin VB.Menu File\n Caption = \"&File\"",
        " Begin VB.Menu Open\n Caption = \"-\"\n Checked = -1\n End",
        " Begin VB.Menu Quit\n Enabled = 0\n End",
        "End",
        "Begin VB.Menu Help\n Caption = \"H\"\n End",
    ]
    .join("\n");
    let file = [vec![3], text("&File"), vec![7, 0xFF]].concat();
    let open = [vec![3], text("-"), vec![4, 0xFF]].concat();
    let quit = [vec![3], text(""), vec![5, 0]].concat();
    let help = [vec![3], text("H")].concat();

    let mut body = form_record(&[], &[]);
    body.push(5);
    body.extend(record(1, None, "File", 19, &file));
    body.push(2);
    body.extend(record(2, None, "Open", 19, &open));
    body.push(2);
    body.extend(record(3, None, "Quit", 19, &quit));
    body.push(3);
    body.push(2);
    body.extend(record(4, None, "Help", 19, &help));
    body.push(3);
    body.push(4);
    assert_eq!(encode(&form(&lines)), program_data(4, &body));
}

fn font_block(name: &str, weight: u16, italic: i8) -> String {
    format!(
        "BeginProperty Font\n Name = \"{name}\"\n Size = 9.75\n Charset = 0\n \
         Weight = {weight}\n Underline = 0\n Italic = {italic}\n Strikethrough = 0\n \
         EndProperty"
    )
}

/// Version, charset, flags, weight, size times 10000, counted name.
fn font_bytes(name: &str, weight: u16, flags: u8) -> Vec<u8> {
    let mut out = vec![1, 0, 0, flags];
    out.extend(weight.to_le_bytes());
    out.extend(97500u32.to_le_bytes());
    out.push(name.len() as u8);
    out.extend(name.as_bytes());
    out
}

#[test]
fn fonts_are_stored_where_they_differ_from_the_form() {
    let lines = [
        font_block("Arial", 700, -1),
        control(
            "Frame",
            "Same",
            &format!("TabIndex = 0\n {}", font_block("Arial", 700, -1)),
        ),
        control(
            "Frame",
            "Other",
            &format!("TabIndex = 1\n {}", font_block("Arial", 400, 0)),
        ),
    ]
    .join("\n");
    let mut form_font = vec![64];
    form_font.extend(font_bytes("Arial", 700, 2));
    let mut body = record(
        0,
        None,
        "F",
        13,
        &[&SCALE[..], &CLIENT, &form_font].concat(),
    );
    body.push(1);
    let same = [vec![5], POSITION_BYTES.to_vec(), vec![18, 0, 0]].concat();
    let other = [
        vec![5],
        POSITION_BYTES.to_vec(),
        vec![18, 1, 0, 27],
        font_bytes("Arial", 400, 0),
    ]
    .concat();
    body.extend(record(1, None, "Same", 3, &same));
    body.push(3);
    body.extend(record(2, None, "Other", 3, &other));
    body.extend([2, 4]);
    assert_eq!(body_of(&encode(&form(&lines))), body);
}

/// A companion file and the offsets of the records appended to it.
fn companion(records: &[(FrxValue, PropKind)]) -> (Vec<u8>, Vec<usize>) {
    let mut file = Vec::new();
    let offsets = records
        .iter()
        .map(|(value, kind)| {
            let at = file.len();
            file.extend(vb6_formats::frx::encode(value, *kind));
            at
        })
        .collect();
    (file, offsets)
}

#[test]
fn pictures_and_long_strings_come_from_the_companion_file() {
    let icon = FrxValue::Picture {
        format: vb6_formats::frx::ImageFormat::Ico,
        data: vec![0, 0, 1, 0, 7],
        clsid: None,
    };
    let (file, at) = companion(&[
        (icon, PropKind::Picture),
        (FrxValue::Empty, PropKind::Picture),
        (FrxValue::Text("two\r\nlines".into()), PropKind::StringLong),
        (FrxValue::Text("cap".into()), PropKind::StringShort),
    ]);
    let lines =
        format!(
        " Icon = \"F.frx\":{:04X}\n Picture = \"F.frx\":{:04X}\n Caption = \"F.frx\":{:04X}\n{}",
        at[0],
        at[1],
        at[3],
        control("TextBox", "E", &format!("TabIndex = 0\n Text = $\"F.frx\":{:04X}", at[2])),
    );
    let mut picture = vec![35, 13, 0, 0, 0, b'l', b't', 0, 0, 5, 0, 0, 0];
    picture.extend([0, 0, 1, 0, 7]);
    let properties = [
        vec![1],
        text("cap"),
        SCALE.to_vec(),
        picture,
        CLIENT.to_vec(),
    ]
    .concat();
    let mut body = record(0, None, "F", 13, &properties);
    body.push(1);
    let edit = [
        vec![4],
        POSITION_BYTES.to_vec(),
        vec![11],
        text("two\r\nlines"),
        vec![18, 0, 0],
    ];
    body.extend(record(1, None, "E", 2, &edit.concat()));
    body.extend([2, 4]);
    let output = encode_with(&form(&lines), &file).unwrap();
    assert_eq!(body_of(&output), body);
}

fn list(items: &[&str]) -> (FrxValue, PropKind) {
    let items = items.iter().map(|s| s.to_string()).collect();
    (FrxValue::List { items, sig: 0 }, PropKind::List)
}

#[test]
fn list_entries_and_their_numbers() {
    let data = FrxValue::ItemData {
        items: vec![b"7".to_vec(), b"-12".to_vec()],
        sig: 3,
    };
    let (file, at) = companion(&[list(&["ab", "cdefg"]), (data, PropKind::ItemData)]);
    let lines = [
        control(
            "ListBox",
            "A",
            &format!(
                "TabIndex = 0\n List = \"F.frx\":{:04X}\n ItemData = \"F.frx\":{:04X}",
                at[0], at[1]
            ),
        ),
        control(
            "ComboBox",
            "B",
            &format!("TabIndex = 1\n List = \"F.frx\":{:04X}", at[0]),
        ),
        control("ListBox", "Empty", "TabIndex = 2"),
    ]
    .join("\n");
    let entries = [
        2, 0, 5, 0, 2, 0, b'a', b'b', 5, 0, b'c', b'd', b'e', b'f', b'g',
    ];
    let a = [
        &[4][..],
        &POSITION_BYTES,
        &[17, 0, 0, 20],
        &entries,
        &[33, 2, 0, 3, 0, 1, 0, b'7', 3, 0, b'-', b'1', b'2'],
    ]
    .concat();
    // Without item data every entry has the number zero.
    let b = [
        &[5][..],
        &POSITION_BYTES,
        &[19, 1, 0, 22],
        &entries,
        &[33, 2, 0, 3, 0, 1, 0, b'0', 1, 0, b'0'],
    ]
    .concat();
    let empty = [&[4][..], &POSITION_BYTES, &[17, 2, 0]].concat();
    let expected = body_with(&[
        record(1, None, "A", 8, &a),
        record(2, None, "B", 7, &b),
        record(3, None, "Empty", 8, &empty),
    ]);
    // The windows of the list boxes keep the 41 pixels asked for.
    let mut environment = environment();
    environment.list_windows = ["A", "Empty"]
        .map(|control| ListWindow {
            control: control.to_string(),
            index: None,
            height: 41,
            minimum_height: 0,
        })
        .to_vec();
    let output = encode_form(
        &parse_frm(&form(&lines)).unwrap(),
        &identity(),
        &environment,
        &|name: &str| (name == "F.frx").then(|| file.clone()),
    )
    .unwrap();
    assert_eq!(body_of(&output), expected);
}

#[test]
fn a_drop_down_list_stores_the_code_of_its_text_without_the_text() {
    let lines = [
        control("ComboBox", "A", "TabIndex = 0\n Style = 2\n Text = \"x\""),
        control("ComboBox", "B", "TabIndex = 1\n Text = \"x\""),
    ]
    .join("\n");
    let a = [&[1, 2, 5][..], &POSITION_BYTES, &[12, 19, 0, 0]].concat();
    let b = [&[5][..], &POSITION_BYTES, &[12, 1, 0, b'x', 0, 19, 1, 0]].concat();
    let expected = body_with(&[record(1, None, "A", 7, &a), record(2, None, "B", 7, &b)]);
    assert_eq!(body_of(&encode(&form(&lines))), expected);
}

#[test]
fn a_user_control_with_property_pages() {
    let pages = FrxValue::PropertyPages(vec!["P1".into(), "General".into()]);
    let (file, at) = companion(&[(pages, PropKind::PropertyPages)]);
    let source = format!(
        "VERSION 5.00\nBegin VB.UserControl U\n ClientLeft = 0\n ClientTop = 0\n \
         ClientWidth = 100\n ClientHeight = 200\n ScaleHeight = 200\n \
         PropertyPages = \"F.frx\":{:04X}\nEnd\n",
        at[0]
    );
    let mut properties = SCALE.to_vec();
    properties.extend([53, 0, 0, 0, 0, 0, 0, 0, 0, 100, 0, 0, 0, 200, 0, 0, 0]);
    properties.extend([78, 2, 0, 0, 0, 3, 0, b'P', b'1', 0, 8, 0]);
    properties.extend(b"General\0");
    let mut body = record(0, None, "U", 40, &properties);
    body.push(4);
    let mut expected = program_data(0, &body);
    expected[37..53].copy_from_slice(&class_identifier(0x33AD_5012));
    assert_eq!(encode_with(&source, &file).unwrap(), expected);
}

#[test]
fn errors() {
    let error = |lines: &str| encode_with(&form(lines), &[]).unwrap_err();
    let bad = |control: &str, property: &str, value: &str| FormError::Refused {
        control: control.into(),
        property: property.into(),
        value: value.into(),
    };
    assert_eq!(
        error(" Colour = 1"),
        FormError::UnknownProperty {
            control: "F".into(),
            property: "Colour".into()
        }
    );
    assert_eq!(error(" DrawWidth = 40000"), bad("F", "DrawWidth", "40000"));
    assert_eq!(
        error(" DrawStyle = -2147483649"),
        bad("F", "DrawStyle", "-2147483649")
    );
    assert_eq!(error(" ScaleMode = 9"), bad("F", "ScaleMode", "9"));
    assert_eq!(error(" Caption = nothing"), bad("F", "Caption", "nothing"));
    assert_eq!(
        error(" Caption = \"\u{4e00}\""),
        FormError::Unmappable("\u{4e00}".into())
    );
    assert_eq!(
        error(" Icon = \"G.frx\":0000"),
        FormError::MissingCompanion("G.frx".into())
    );
    assert!(matches!(
        error(" Icon = \"F.frx\":0000"),
        FormError::Companion(FrxError::UnexpectedEof { .. })
    ));
    let many: String = (0..255)
        .map(|i| format!("Begin VB.Menu M{i}\n End\n"))
        .collect();
    assert_eq!(error(&many), FormError::TooManyControls);
    assert_eq!(
        encode_with("VERSION 1.0 CLASS\nAttribute VB_Name = \"C\"\n", &[]),
        Err(FormError::NotAForm)
    );
    assert_eq!(
        encode_with("VERSION 5.00\nBegin VB.Frame B\nEnd\n", &[]),
        Err(FormError::NotAForm)
    );
}

#[test]
fn the_most_controls_a_form_can_number() {
    let many: String = (0..254)
        .map(|i| format!("Begin VB.Menu M{i}\n End\n"))
        .collect();
    assert_eq!(encode(&form(&many))[4], 254);
}

/// A form with these client lines, encoded with or without what its window reports.
fn client_form(lines: &str, window: bool) -> Result<Vec<u8>, FormError> {
    let source = format!("VERSION 5.00\nBegin VB.Form F\n{lines}\nEnd\n");
    let mut environment = environment();
    if window {
        environment.form_windows.push(FormWindow {
            control: "f".to_string(),
            left: 4,
            top: 23,
            width: 312,
            height: 213,
        });
    }
    encode_form(
        &parse_frm(&source).unwrap(),
        &identity(),
        &environment,
        &|_: &str| None,
    )
}

/// The body of an empty form with this client rectangle.
fn client_body(rectangle: [i32; 4]) -> Vec<u8> {
    let mut client = vec![53];
    client.extend(rectangle.into_iter().flat_map(i32::to_le_bytes));
    let mut body = record(0, None, "F", 13, &[&SCALE[..], &client].concat());
    body.push(4);
    body
}

#[test]
fn a_client_area_with_a_width_and_height_starts_at_the_origin() {
    let output = client_form("ClientWidth = 4680\nClientHeight = 3090", false).unwrap();
    assert_eq!(body_of(&output), client_body([0, 0, 4680, 3090]));

    let output = client_form(
        "ClientTop = 345\nClientWidth = 4680\nClientHeight = 3090",
        false,
    )
    .unwrap();
    assert_eq!(body_of(&output), client_body([0, 345, 4680, 3090]));

    // One pixel is enough: the edges are rounded to pixels, not the size.
    for (lines, rectangle) in [
        ("ClientWidth = 8\nClientHeight = 6", [0, 0, 8, 6]),
        (
            "ClientLeft = 7\nClientTop = 5\nClientWidth = 1\nClientHeight = 1",
            [7, 5, 1, 1],
        ),
    ] {
        let output = client_form(lines, false).unwrap();
        assert_eq!(body_of(&output), client_body(rectangle), "{lines}");
    }
}

#[test]
fn a_form_without_a_client_area_takes_that_of_its_window() {
    let window = client_body([60, 276, 4680, 2556]);
    for lines in [
        "",
        "ClientLeft = 60\nClientTop = 345",
        "ClientWidth = 4680",
        "ClientHeight = 3090",
        // Less than half a pixel.
        "ClientWidth = 7\nClientHeight = 3090",
        "ClientWidth = 4680\nClientHeight = 5",
        "ClientWidth = -4680\nClientHeight = 3090",
    ] {
        let output = client_form(lines, true).unwrap();
        assert_eq!(body_of(&output), window, "{lines}");
        assert_eq!(
            client_form(lines, false),
            Err(FormError::MissingClientArea {
                control: "F".to_string()
            }),
            "{lines}"
        );
    }
}

#[test]
fn the_window_lines_of_a_form_with_a_client_area_change_nothing() {
    let client = "ClientLeft = 60\nClientTop = 345\nClientWidth = 4680\nClientHeight = 3090";
    for lines in [
        "Left = 100",
        "Top = 100",
        "Width = 9000",
        "Height = 4000",
        "Left = -200000\nTop = 7\nWidth = 0\nHeight = 0",
    ] {
        let output = client_form(&format!("{lines}\n{client}"), false).unwrap();
        assert_eq!(body_of(&output), client_body([60, 345, 4680, 3090]), "{lines}");
    }
    // A client line that is missing is zero, whatever the window line says.
    let output = client_form(
        "Left = 900\nTop = 900\nClientWidth = 4680\nClientHeight = 3090",
        false,
    )
    .unwrap();
    assert_eq!(body_of(&output), client_body([0, 0, 4680, 3090]));
}

#[test]
fn the_window_lines_of_a_form_without_a_client_area_leave_the_window_to_be_measured() {
    for lines in [
        "Left = 100\nTop = 100\nWidth = 9000\nHeight = 4000",
        "Height = 4000",
        "ClientWidth = 4680\nHeight = 4000",
    ] {
        let output = client_form(lines, true).unwrap();
        assert_eq!(body_of(&output), client_body([60, 276, 4680, 2556]), "{lines}");
        assert_eq!(
            client_form(lines, false),
            Err(FormError::MissingClientArea {
                control: "F".to_string()
            }),
            "{lines}"
        );
    }
}

#[test]
fn a_window_size_of_a_form_below_zero_is_refused() {
    for (name, value) in [("Width", "-15"), ("Height", "-12")] {
        assert_eq!(
            client_form(&format!("{name} = {value}"), true),
            Err(FormError::Refused {
                control: "F".to_string(),
                property: name.to_string(),
                value: value.to_string(),
            })
        );
    }
}

#[test]
fn every_entry_has_one_number_however_many_are_given() {
    // Fewer numbers than entries, and more.
    for (given, stored) in [
        (vec![" 007q"], ["7", "0", "0"]),
        (vec!["+5", "-0", "4294967297", "9"], ["5", "0", "1"]),
        (vec!["\t-12.5", "q1", ""], ["-12", "0", "0"]),
    ] {
        let data = FrxValue::ItemData {
            items: given.iter().map(|s| s.as_bytes().to_vec()).collect(),
            sig: 3,
        };
        let (file, at) = companion(&[list(&["ab", "c\0d", ""]), (data, PropKind::ItemData)]);
        let lines = control(
            "ComboBox",
            "B",
            &format!(
                "TabIndex = 0\n List = \"F.frx\":{:04X}\n ItemData = \"F.frx\":{:04X}",
                at[0], at[1]
            ),
        );
        let mut numbers = vec![33, 3, 0, 3, 0];
        for number in stored {
            numbers.extend((number.len() as u16).to_le_bytes());
            numbers.extend_from_slice(number.as_bytes());
        }
        // An entry ends at its first NUL.
        let properties = [
            &[5][..],
            &POSITION_BYTES,
            &[19, 0, 0, 22, 3, 0, 3, 0, 2, 0, b'a', b'b', 1, 0, b'c', 0, 0],
            &numbers,
        ]
        .concat();
        let expected = body_with(&[record(1, None, "B", 7, &properties)]);
        let output = encode_with(&form(&lines), &file).unwrap();
        assert_eq!(body_of(&output), expected, "{given:?}");
    }
}

#[test]
fn a_line_without_end_points_has_them_at_the_origin() {
    let mut properties = Vec::new();
    for code in 3..=6 {
        properties.extend([code, 0, 0, 0, 0]);
    }
    let expected = body_with(&[record(1, None, "C", 23, &properties)]);
    assert_eq!(body_of(&encode(&form("Begin VB.Line C\n End"))), expected);
}

#[test]
fn a_data_control_with_nothing_set() {
    let mut properties = vec![2, 0, 0, 0, 0, 0x74, 4, 0xC0, 0];
    properties.extend([18, 0, 0, 19, 0, 0, 22, 0, 23, 0, 24, 0, 0]);
    properties.extend([27, 0, 0, 37, 1, 44, 2, 45, 0]);
    let expected = body_with(&[record(1, None, "D", 37, &properties)]);
    assert_eq!(body_of(&encode(&form("Begin VB.Data D\n End"))), expected);
}

#[test]
fn a_control_without_a_place_is_at_the_origin() {
    let inner = "Begin VB.Frame B\n TabIndex = 0\n Width = 30\n Height = 45\n End\n \
                 Begin VB.Timer T\n End";
    let mut properties = vec![5];
    properties.extend([0i16, 0, 30, 45].iter().flat_map(|n| n.to_le_bytes()));
    properties.extend([18, 0, 0]);
    let expected = body_with(&[
        record(1, None, "B", 3, &properties),
        record(2, None, "T", 11, &[7, 0, 0, 0, 0, 8, 0, 0, 0, 0]),
    ]);
    assert_eq!(body_of(&encode(&form(inner))), expected);
}

/// The tab indexes stored for command buttons whose lines are given, in load order.
fn tab_indexes(lines: &[Option<&str>]) -> Vec<i16> {
    let buttons: Vec<String> = lines
        .iter()
        .enumerate()
        .map(|(i, line)| {
            let tab = line.map_or(String::new(), |n| format!(" TabIndex = {n}\n"));
            format!("Begin VB.CommandButton B{i}\n{tab} Width = 0\n Height = 0\n End")
        })
        .collect();
    let output = encode(&form(&buttons.join("\n")));
    let stored: Vec<i16> = (0..lines.len())
        .map(|i| {
            // A record ends with the code of the tab index, the index and the end mark.
            let name = text(&format!("B{i}"));
            let at = output
                .windows(name.len())
                .position(|w| w == name)
                .expect("a record");
            let length = usize::from(output[at - 5]);
            let end = at - 5 + length;
            assert_eq!((output[end - 4], output[end - 1]), (17, 0xFF));
            i16::from_le_bytes([output[end - 3], output[end - 2]])
        })
        .collect();
    stored
}

#[test]
fn tab_indexes_become_a_full_order() {
    let order = |lines: &[&str]| tab_indexes(&lines.iter().map(|&l| Some(l)).collect::<Vec<_>>());
    assert_eq!(order(&["2", "0", "1"]), [2, 0, 1]);
    // A number past the last is given up for the first free one.
    assert_eq!(order(&["0", "5"]), [0, 1]);
    assert_eq!(order(&["9", "1", "32767"]), [0, 1, 2]);
    // The first control to take a number keeps it.
    assert_eq!(order(&["1", "1", "1"]), [1, 0, 2]);
    assert_eq!(tab_indexes(&[None, Some("0"), None]), [1, 0, 2]);
}

#[test]
fn tab_indexes_run_over_all_containers_in_load_order() {
    let inner = "Begin VB.Frame A\n Width = 0\n Height = 0\n \
                 Begin VB.Label L\n Width = 0\n Height = 0\n End\n End\n \
                 Begin VB.Timer T\n End\n \
                 Begin VB.Frame C\n TabIndex = 0\n Width = 0\n Height = 0\n End";
    let zero = [0i16; 4]
        .iter()
        .flat_map(|n| n.to_le_bytes())
        .collect::<Vec<u8>>();
    let with = |code: u8, tail: &[u8]| [&[code][..], &zero, tail].concat();
    let mut body = record(
        0,
        None,
        "F",
        13,
        &[&[25, 1, 0, 0x42, 0][..], &CLIENT].concat(),
    );
    body.push(1);
    body.extend(record(1, None, "A", 3, &with(5, &[18, 1, 0])));
    body.push(1);
    body.extend(record(2, None, "L", 1, &with(5, &[18, 2, 0])));
    body.push(2);
    body.push(3);
    body.extend(record(3, None, "T", 11, &[7, 0, 0, 0, 0, 8, 0, 0, 0, 0]));
    body.push(3);
    body.extend(record(4, None, "C", 3, &with(5, &[18, 0, 0])));
    body.extend([2, 4]);
    assert_eq!(body_of(&encode(&form(inner))), body);
}

#[test]
fn a_picture_takes_no_block() {
    for (class, property) in [
        ("PictureBox", "Picture"),
        ("PictureBox", "DragIcon"),
        ("CommandButton", "DownPicture"),
        ("CheckBox", "DisabledPicture"),
        ("CommandButton", "MouseIcon"),
    ] {
        let lines = format!("BeginProperty {property}\n EndProperty");
        assert_eq!(
            encode_with(&form(&control(class, "C", &lines)), &[]),
            Err(FormError::BlockForValue {
                control: "C".to_string(),
                property: property.to_string(),
            })
        );
    }
}

#[test]
fn a_property_that_holds_no_object_takes_no_block() {
    for property in ["Text", "Left", "DataSource"] {
        let lines = format!("BeginProperty {property}\n EndProperty");
        assert_eq!(
            encode_with(&form(&control("TextBox", "T", &lines)), &[]),
            Err(FormError::BlockForValue {
                control: "T".to_string(),
                property: property.to_string(),
            })
        );
    }
}

#[test]
fn a_block_for_a_property_the_class_lacks_is_an_error() {
    assert_eq!(
        encode_with(&form("BeginProperty DataFormat\n EndProperty"), &[]),
        Err(FormError::UnknownProperty {
            control: "F".to_string(),
            property: "DataFormat".to_string(),
        })
    );
}

#[test]
fn the_classes_without_a_window() {
    let windowless: Vec<&str> = vb6_make::forms::tables::CLASSES
        .iter()
        .filter(|c| c.is_windowless())
        .map(|c| c.name)
        .collect();
    assert_eq!(windowless, ["Label", "Shape", "Line", "Image", "OLE"]);
}

#[test]
fn the_bindings_of_an_embedded_object_container_are_never_stored() {
    // It has no data member and takes no bound properties.
    let ole = vb6_make::forms::tables::CLASSES
        .iter()
        .find(|c| c.name == "OLE")
        .unwrap();
    let bindings = ole.properties.iter().find(|p| p.name == "Bindings").unwrap();
    assert_eq!((bindings.code, bindings.kind), (68, vb6_make::forms::class::Kind::Omitted));
    assert!(!ole.knows("DataMember"));
}

#[test]
fn an_embedded_object_container_without_a_saved_object() {
    let lines = control("OLE", "O", "Class = \"Package\"\n TabIndex = 0");
    let mut properties = vec![3];
    properties.extend(POSITION_BYTES);
    properties.extend([15, 0, 0, 17]);
    properties.extend(text("Package"));
    properties.push(45);
    let expected = body_with(&[record(1, None, "O", 38, &properties)]);
    assert_eq!(body_of(&encode(&form(&lines))), expected);
}

#[test]
#[should_panic(expected = "store the saved state of the embedded object of O")]
fn the_saved_object_of_a_container_is_not_handled() {
    let lines = control("OLE", "O", "OleObjectBlob = \"F.frx\":0000\n TabIndex = 0");
    let _ = encode_with(&form(&lines), &[1, 0]);
}

#[test]
fn wide_text_is_what_the_system_makes_of_the_bytes() {
    let lines = "Begin VB.Data D\n Connect = \"F.frx\":0000\n DatabaseName = \"\"\n \
                 Exclusive = 0\n ReadOnly = 0\n RecordSource = \"\"\n Options = 0\n \
                 RecordsetType = 1\n DefaultType = 2\n DefaultCursorType = 0\n Left = 1\n \
                 Top = 2\n End";
    // 0x81 has no character of its own in this code page.
    let companion = [2, 0x81, 0xE9];
    let mut properties = vec![2, 1, 0, 2, 0, 0x74, 4, 0xC0, 0];
    properties.extend([18, 2, 0, 0x81, 0, 0xE9, 0, 19, 0, 0, 22, 0, 23, 0, 24, 0, 0]);
    properties.extend([27, 0, 0, 37, 1, 44, 2, 45, 0]);
    let expected = body_with(&[record(1, None, "D", 37, &properties)]);
    assert_eq!(
        body_of(&encode_with(&form(lines), &companion).unwrap()),
        expected
    );
}

/// Names are compared as the system compares them, accented letters included, and an
/// array keeps the spelling of its first element.
#[test]
fn accented_names_are_one_name_whatever_their_case() {
    let lines = [
        control("CommandButton", "\u{c9}t\u{e9}", "Index = 0\n TabIndex = 0"),
        control("CommandButton", "\u{e9}T\u{c9}", "Index = 1\n TabIndex = 1"),
        control("CommandButton", "Ete", "TabIndex = 2"),
    ]
    .join("\n");
    let element = |number: u8, name: &[u8], index: Option<u8>, tab: u8| {
        let mut properties = index.map_or_else(Vec::new, |i| vec![2, i, 0]);
        properties.push(4);
        properties.extend(POSITION_BYTES);
        properties.extend([17, tab, 0]);
        let mut out = record(number, index.map(i16::from), "?", 4, &properties);
        // The name in its ANSI bytes: length, bytes, NUL.
        let at = if index.is_some() { 7 } else { 5 };
        let mut stored = vec![name.len() as u8, 0];
        stored.extend(name);
        stored.push(0);
        out.splice(at..at + 4, stored);
        let length = out.len() as u16;
        out[..2].copy_from_slice(&length.to_le_bytes());
        out
    };
    let records = [
        element(1, b"\xc9t\xe9", Some(0), 0),
        element(1, b"\xc9t\xe9", Some(1), 1),
        element(2, b"Ete", None, 2),
    ];
    assert_eq!(
        encode(&form(&lines)),
        program_data(2, &body_with(&records))
    );
}

#[cfg(windows)]
#[test]
fn faces_are_those_the_screen_lists() {
    use vb6_make::forms::scale::system_face_charset;
    assert_eq!(system_face_charset(b"Symbol"), Some(2));
    assert_eq!(system_face_charset(b"sYMBOL"), Some(2));
    assert_eq!(system_face_charset(b"No such face here"), None);
}

fn try_encode(source: &str) -> Result<Vec<u8>, FormError> {
    encode_form(
        &parse_frm(source).unwrap(),
        &identity(),
        &environment(),
        &|_: &str| None,
    )
}

/// A data control whose `Connect` string is in a companion file of any name.
fn connected(file: &str, offset: &str) -> Result<Vec<u8>, FormError> {
    let lines = format!(
        "Begin VB.Data D\n Connect = \"{file}\":{offset}\n Left = 1\n Top = 2\n End"
    );
    encode_form(
        &parse_frm(&form(&lines)).unwrap(),
        &identity(),
        &environment(),
        &|_: &str| Some(vec![2, b'a', b'b', 2, b'c', b'd']),
    )
}

#[test]
fn a_long_companion_name_leaves_out_the_end_of_the_offset() {
    let name = |length: usize| format!("C:\\{}.frx", "n".repeat(length - 7));
    let first = connected("F.frx", "0000").unwrap();
    let second = connected("F.frx", "0003").unwrap();
    assert_ne!(first, second);
    // The name, the colon and the digits are read up to 261 bytes.
    assert_eq!(connected(&name(256), "0003").unwrap(), second);
    assert_eq!(connected(&name(257), "0003").unwrap(), first);
    assert_eq!(connected(&name(259), "3").unwrap(), second);
    assert_eq!(connected(&name(259), "03").unwrap(), first);
}

fn rejected(control: &str, property: &str, file: &str) -> FormError {
    FormError::CompanionRefused {
        control: control.to_string(),
        property: property.to_string(),
        file: file.to_string(),
    }
}

/// A companion file name of `length` bytes.
fn long_name(length: usize) -> String {
    format!("{}.frx", "n".repeat(length - 4))
}

fn refused(property: &str, value: &str) -> FormError {
    FormError::Refused {
        control: "D".to_string(),
        property: property.to_string(),
        value: value.to_string(),
    }
}

#[test]
fn a_companion_as_long_as_the_longest_path_is_not_opened() {
    for length in [260, 263] {
        let name = long_name(length);
        assert_eq!(connected(&name, "0000"), Err(rejected("D", "Connect", &name)));
    }
}

#[test]
fn a_long_companion_name_after_a_dollar_is_not_opened_either() {
    let name = long_name(260);
    let lines = format!("Begin VB.Data D\n Connect = $\"{name}\":0000\n End");
    assert_eq!(try_encode(&form(&lines)), Err(refused("Connect", &name)));
}

#[test]
fn a_number_is_not_read_from_a_long_companion_name() {
    let name = format!("{}1.frx", "0".repeat(258));
    let lines = format!("Begin VB.Data D\n Left = \"{name}\":0000\n End");
    assert_eq!(try_encode(&form(&lines)), Err(rejected("D", "Left", &name)));
}

#[test]
fn a_picture_is_not_read_from_a_long_companion_name() {
    let name = long_name(261);
    let lines = format!(" Icon = \"{name}\":0000");
    assert_eq!(try_encode(&form(&lines)), Err(rejected("F", "Icon", &name)));
}

#[test]
fn a_companion_name_that_cannot_be_read_is_refused() {
    for length in [264, 400] {
        assert_eq!(
            connected(&long_name(length), "0000"),
            Err(FormError::CompanionNameTooLong(length))
        );
    }
}

#[test]
fn a_block_member_with_a_long_companion_name_is_refused() {
    for length in [260, 263] {
        let name = long_name(length);
        let lines = format!(
            "Begin VB.Data D\n BeginProperty DataFormat\n Format = \"{name}\":0000\n \
             EndProperty\n End"
        );
        assert_eq!(try_encode(&form(&lines)), Err(rejected("D", "Format", &name)));
    }
}

/// The bytes of the `Connect` line `file`:`offset`, and the names of the companion
/// files asked for.
fn asked(line: &str) -> (Result<Vec<u8>, FormError>, Vec<String>) {
    let lines = format!("Begin VB.Data D\n Connect = {line}\n Left = 1\n Top = 2\n End");
    let names = std::cell::RefCell::new(Vec::new());
    let result = encode_form(
        &parse_frm(&form(&lines)).unwrap(),
        &identity(),
        &environment(),
        &|name: &str| {
            names.borrow_mut().push(name.to_string());
            Some(vec![2, b'a', b'b', 2, b'c', b'd'])
        },
    );
    let mut names = names.into_inner();
    names.dedup();
    (result, names)
}

/// A name of `length` bytes that starts with `head`.
fn padded(head: &str, length: usize) -> String {
    format!("{head}{}", "n".repeat(length - head.len()))
}

#[test]
fn a_long_companion_name_with_a_colon_names_the_file_before_it() {
    let (short, _) = asked("\"F.frx\":0003");
    let (start, _) = asked("\"F.frx\":0000");
    for length in [261, 263] {
        for (head, expected) in [("F.frx:0000", &start), ("F.frx:3 ", &short)] {
            let (result, names) = asked(&format!("\"{}\":0000", padded(head, length)));
            assert_eq!(&result, expected, "{head} {length}");
            assert_eq!(names, ["F.frx"]);
        }
        // Nothing before the colon but a drive letter: that is the file.
        let (result, names) = asked(&format!("\"{}\":0003", padded("C:", length)));
        assert_eq!(result, start);
        assert_eq!(names, ["C"]);
    }
}

#[test]
fn a_companion_name_of_the_longest_path_length_keeps_its_own_colon() {
    let name = padded("C:\\", 260);
    assert_eq!(
        asked(&format!("\"{name}\":0000")),
        (Err(rejected("D", "Connect", &name)), vec![])
    );
}

#[test]
fn a_companion_name_that_is_still_too_long_before_its_colon_is_not_opened() {
    let name = format!("{}:1", "n".repeat(260));
    assert_eq!(
        asked(&format!("\"{name}\":0000")),
        (Err(rejected("D", "Connect", &name)), vec![])
    );
}

#[test]
fn any_name_before_a_colon_is_a_companion_file_quoted_or_not() {
    let expected = asked("\"F.frx\":0003").0.unwrap();
    for (line, file) in [
        ("\"data.bin\":0003", "data.bin"),
        ("data.bin:0003", "data.bin"),
        ("C:\\forms\\F:3", "C:\\forms\\F"),
        ("\"a:b\":3", "a:b"),
    ] {
        let (result, names) = asked(line);
        assert_eq!(result.unwrap(), expected, "{line}");
        assert_eq!(names, [file], "{line}");
    }
}

/// The compiled form with a data control that has `lines`; only the files in `files`
/// exist, each holding the short strings `ab` and `cd`.
fn with_files(lines: &str, files: &[&str]) -> Result<Vec<u8>, FormError> {
    let lines = format!("Begin VB.Data D\n{lines}\n End");
    encode_form(
        &parse_frm(&form(&lines)).unwrap(),
        &identity(),
        &environment(),
        &|name: &str| files.contains(&name).then(|| vec![2, b'a', b'b', 2, b'c', b'd']),
    )
}

fn two_files(first: &str, second: &str) -> Result<Vec<u8>, FormError> {
    let lines = format!(" Connect = \"{first}\":0000\n DatabaseName = \"{second}\":0003");
    with_files(&lines, &[first, second])
}

#[test]
fn a_second_companion_file_of_a_control_is_refused() {
    for (first, second) in [
        ("a.frx", "b.frx"),
        ("a.frx", "a.frx."),
        ("a.frx", "sub\\a.frx"),
        ("a.frx", "C:\\a.frx"),
        ("a.frx", "C:a.frx"),
        ("a.frx", "\\\\server\\share\\a.frx"),
        ("\u{e9}.frx", "\u{e8}.frx"),
        ("\u{e9}.frx", "e.frx"),
        ("a\u{e9}.frx", "a\u{c9}\u{c9}.frx"),
    ] {
        assert_eq!(
            two_files(first, second),
            Err(rejected("D", "DatabaseName", second)),
            "{second}"
        );
    }
}

#[test]
fn companion_names_of_one_full_path_are_one_file() {
    let expected = two_files("a.frx", "a.frx").unwrap();
    for (first, second) in [
        ("a.frx", "A.FRX"),
        ("a.frx", ".\\a.frx"),
        ("a.frx", "sub/../a.frx"),
        ("a.frx", "C:\\work\\a.frx"),
        ("a.frx", "c:/WORK/a.frx"),
        ("a.frx", "..\\work\\a.frx"),
        ("C:a.frx", "C:\\current\\a.frx"),
        ("\u{e9}.frx", "\u{c9}.frx"),
        ("\u{e0}b\u{fc}\\c.frx", "\u{c0}B\u{dc}\\C.FRX"),
        ("\\\\s\\sh\\a.frx", "\\\\S\\sh\\.\\a.frx"),
    ] {
        assert_eq!(two_files(first, second).as_ref(), Ok(&expected), "{second}");
    }
}

#[test]
fn each_control_has_a_companion_file_of_its_own() {
    let lines = " Connect = \"a.frx\":0000\n End\n Begin VB.Data E\n Connect = \"b.frx\":0000";
    assert!(with_files(lines, &["a.frx", "b.frx"]).is_ok());
}

#[test]
fn a_block_member_names_the_same_companion_file_as_the_lines() {
    let lines = |file: &str| {
        format!(
            " Connect = \"a.frx\":0000\n BeginProperty Font\n Name = \"{file}\":0003\n \
             EndProperty"
        )
    };
    assert_eq!(with_files(&lines("a.frx"), &["a.frx"]).map(|_| ()), Ok(()));
    assert_eq!(
        with_files(&lines("b.frx"), &["a.frx", "b.frx"]),
        Err(rejected("D", "Name", "b.frx"))
    );
}

#[test]
fn a_dollar_reference_to_a_second_file_leaves_its_name() {
    let number = with_files(" Connect = \"a.frx\":0000\n Left = 12", &["a.frx"]).unwrap();
    let lines = " Connect = \"a.frx\":0000\n Left = $\"12\":0000";
    assert_eq!(with_files(lines, &["a.frx", "12"]), Ok(number));
    let lines = " Connect = \"a.frx\":0000\n DatabaseName = $\"b.frx\":0000";
    assert_eq!(
        with_files(lines, &["a.frx", "b.frx"]),
        Err(refused("DatabaseName", "b.frx"))
    );
}

#[test]
fn a_dollar_reference_to_a_missing_file_leaves_its_name_and_opens_nothing() {
    let number = with_files(" Left = 12\n Connect = \"a.frx\":0000", &["a.frx"]).unwrap();
    let lines = " Left = $\"12\":0000\n Connect = \"a.frx\":0000";
    assert_eq!(with_files(lines, &["a.frx"]), Ok(number));
}

#[test]
fn what_a_refused_dollar_reference_leaves_is_a_reference_again_if_it_has_a_colon() {
    let lines = " Connect = \"a.frx\":0000\n DatabaseName = $\"C:\\b.frx\":0000";
    assert_eq!(
        with_files(lines, &["a.frx", "C"]),
        Err(rejected("D", "DatabaseName", "C"))
    );
    // Left with a name whose colon leads to the open file, the line reads that file.
    let expected = two_files("a.frx", "a.frx").unwrap();
    let lines = " Connect = \"a.frx\":0000\n DatabaseName = $\"a.frx:3\":0000";
    let inner = with_files(lines, &["a.frx"]);
    assert_eq!(inner, Ok(expected));
}

#[test]
fn a_missing_companion_file_is_reported() {
    assert_eq!(
        with_files(" Connect = \"a.frx\":0000", &[]),
        Err(FormError::MissingCompanion("a.frx".to_string()))
    );
}

#[test]
fn a_companion_name_with_no_full_path_is_refused() {
    for name in ["\\a.frx", "sub\\\\a.frx", "..\\..\\a.frx", "Q:a.frx"] {
        assert_eq!(
            with_files(&format!(" Connect = \"{name}\":0000"), &[name]),
            Err(FormError::CompanionPath(name.to_string())),
            "{name}"
        );
    }
}
