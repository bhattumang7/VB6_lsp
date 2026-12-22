//! Whole-output tests of the compiled form data: every expected byte is written out.

use vb6_formats::frm::parse_frm;
use vb6_formats::frx::records::StdFontRecord;
use vb6_formats::frx::{FrxError, FrxValue, PropKind};
use vb6_make::forms::{
    encode_form, Axis, Environment, FormError, FormIdentity, Scale, ScrollBarMetrics,
};

fn environment() -> Environment {
    Environment {
        twips_per_pixel_x: 15,
        twips_per_pixel_y: 12,
        default_font: StdFontRecord {
            charset: 0,
            flags: 0,
            weight: 400,
            size_times_10k: 82500,
            name: b"MS Sans Serif".to_vec(),
        },
        scroll_bars: ScrollBarMetrics {
            vertical_width: 17,
            vertical_arrow_height: 18,
            horizontal_height: 19,
            horizontal_arrow_width: 21,
        },
    }
}

fn identity() -> FormIdentity {
    FormIdentity {
        identifiers: [[0x11; 16], [0x22; 16], [0x33; 16]],
        project_value: 0x0409,
    }
}

fn encode_with(source: &str, companion: &[u8]) -> Result<Vec<u8>, FormError> {
    let form = parse_frm(source).unwrap();
    let files = |name: &str| (name == "F.frx").then(|| companion.to_vec());
    encode_form(&form, &identity(), &environment(), &files)
}

fn encode(source: &str) -> Vec<u8> {
    encode_with(source, &[]).unwrap()
}

/// A designer file with `lines` inside the form's block.
fn form(lines: &str) -> String {
    format!(
        "VERSION 5.00\nBegin VB.Form F\n ClientLeft = 60\n ClientTop = 345\n \
         ClientWidth = 4680\n ClientHeight = 3090\n{lines}\nEnd\n"
    )
}

/// A counted, NUL-terminated string.
fn text(s: &str) -> Vec<u8> {
    let mut out = (s.len() as u16).to_le_bytes().to_vec();
    out.extend_from_slice(s.as_bytes());
    out.push(0);
    out
}

/// A record: length, number, array index, name, type, properties, terminator.
fn record(id: u8, index: Option<i16>, name: &str, type_code: u8, properties: &[u8]) -> Vec<u8> {
    let mut body = vec![id];
    if let Some(index) = index {
        body.extend_from_slice(&index.to_le_bytes());
    }
    body.extend(text(name));
    body.push(type_code);
    body.extend_from_slice(properties);
    body.push(0xFF);
    let mut length = body.len() as u32 + 4;
    if index.is_some() {
        length |= 0x8000_0000;
    }
    [length.to_le_bytes().to_vec(), body].concat()
}

/// The client rectangle of [`form`], as the form stores it.
const CLIENT: [u8; 17] = [
    53, 60, 0, 0, 0, 0x59, 1, 0, 0, 0x48, 0x12, 0, 0, 0x12, 0x0C, 0, 0,
];
/// Scale mode twips, transparent text.
const SCALE: [u8; 5] = [25, 1, 0, 2, 0];

/// The record of the empty form, with `before` ahead of the scale mode, `between` after it.
fn form_record(before: &[u8], between: &[u8]) -> Vec<u8> {
    record(
        0,
        None,
        "F",
        13,
        &[before, &SCALE, between, &CLIENT].concat(),
    )
}

/// The whole data around a body.
fn program_data(highest_id: u8, body: &[u8]) -> Vec<u8> {
    let mut out = vec![0xFF, 0xCC, 0x31, 0x00, highest_id];
    out.extend([0x11; 16]);
    out.extend([0x22; 16]);
    out.extend([0x33; 16]);
    out.extend([0; 32]);
    out.extend([0x09, 0x04, 0, 0]);
    out.extend((body.len() as u32 + 4).to_le_bytes());
    out.extend_from_slice(body);
    out
}

/// The body of a form with these controls directly on it.
fn body_with(children: &[Vec<u8>]) -> Vec<u8> {
    let mut body = form_record(&[], &[]);
    body.push(1);
    body.extend(children.join(&3u8));
    body.extend([2, 4]);
    body
}

/// The records-and-markers part of the output.
fn body_of(output: &[u8]) -> &[u8] {
    &output[93..]
}

const POSITION: &str = "Left = 120\n Top = 240\n Width = 1215\n Height = 495";
const POSITION_BYTES: [u8; 8] = [120, 0, 240, 0, 0xBF, 4, 0xEF, 1];

fn control(class: &str, name: &str, lines: &str) -> String {
    format!("Begin VB.{class} {name}\n {lines}\n {POSITION}\n End")
}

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
    expected.extend([[0x11u8; 16], [0x22; 16], [0x33; 16]].concat());
    expected.extend([0; 32]);
    expected.extend([9, 4, 0, 0]);
    expected.extend([38, 0, 0, 0]);
    expected.extend([33, 0, 0, 0, 0, 1, 0, b'F', 0, 13]);
    expected.extend(SCALE);
    expected.extend(CLIENT);
    expected.extend([0xFF, 4]);
    assert_eq!(encode(&form("")), expected);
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
    let expected = program_data(2, &body_with(&[timer, element("C", 0), element("c", 1)]));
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
    let picture = [5, 1, 0, 2, 0, 3, 0, 4, 0, 18, 0, 0, 26, 3, 0, 1, 0];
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
    let mut body = record(0, None, "F", 13, &[&[25, 2, 0, 2, 0][..], &CLIENT].concat());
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
                 Width = -3.5\n Height = 4.4\n End\n \
                 Begin VB.Timer T\n Left = 7.9\n Top = 8.5\n End";
    let frame = |v: [i16; 4]| {
        let mut p = vec![5];
        p.extend(v.iter().flat_map(|n| n.to_le_bytes()));
        p.extend([18, 0, 0]);
        record(1, None, "B", 3, &p)
    };
    let timer = |x: u8, y: u8| record(2, None, "T", 11, &[7, x, 0, 0, 0, 8, y, 0, 0, 0]);

    // The frame has a window, so it comes before the timer. In twips the number is rounded,
    // and the negative width is refused, which leaves the frame without one.
    let expected = body_with(&[frame([2, 3, 0, 4]), timer(8, 8)]);
    assert_eq!(body_of(&encode(&form(inner))), expected);

    // In pixels the fraction is dropped and the size loses its sign.
    let mut body = record(0, None, "F", 13, &[&[25, 3, 0, 3, 0][..], &CLIENT].concat());
    body.push(1);
    body.extend(frame([1, 2, 3, 4]));
    body.push(3);
    body.extend(timer(7, 8));
    body.extend([2, 4]);
    let lines = format!(" ScaleMode = 3\n{inner}");
    assert_eq!(body_of(&encode(&form(&lines))), body);
}

#[test]
fn only_a_size_that_stays_below_zero_is_refused_in_twips() {
    let inner = "Begin VB.Frame B\n TabIndex = 0\n Left = -1.5\n Top = -2.5\n \
                 Width = -0.4\n Height = -0.6\n End";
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
    assert_eq!(pixels.size(Axis::Horizontal, -31.9), 31);
    assert_eq!(pixels.position(Axis::Vertical, 25.5), 25);
    assert_eq!(pixels.size(Axis::Vertical, -0.9), 0);

    // Every whole number of twips comes back from the units of each fixed scale.
    for mode in 1..=7 {
        let scale = Scale::of_mode(mode, &environment()).unwrap();
        for n in -20_000..=20_000 {
            let value = n as f32;
            for axis in [Axis::Horizontal, Axis::Vertical] {
                assert_eq!(scale.position(axis, value), n, "mode {mode}");
                let size = if mode == 1 { n.max(0) } else { n.abs() };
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
    assert_eq!(Scale::TWIPS.size(Axis::Vertical, 3e9), 0);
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
    let output = encode_with(&form(&lines), &file).unwrap();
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
    assert_eq!(encode_with(&source, &file).unwrap(), program_data(0, &body));
}

#[test]
fn errors() {
    let error = |lines: &str| encode_with(&form(lines), &[]).unwrap_err();
    let bad = |control: &str, property: &str, value: &str| FormError::BadValue {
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
    assert_eq!(error(" DrawStyle = 256"), bad("F", "DrawStyle", "256"));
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
    assert_eq!(
        error(
            "Begin VB.Frame B\n TabIndex = 0\n Left = 0\n Top = 0\n Width = 0\n Height = 0\n \
               Begin VB.Menu M\n End\n End"
        ),
        FormError::MisplacedMenu("M".into())
    );
    assert_eq!(
        error("Begin VB.Menu M\n Begin VB.Timer T\n End\n End"),
        FormError::MisplacedMenu("T".into())
    );
    assert_eq!(
        error("BeginProperty Font\n Name = \"Arial\"\n EndProperty"),
        FormError::MissingProperty {
            control: "F".into(),
            property: "Font.Size".into()
        }
    );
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

#[test]
#[should_panic(expected = "a control of another library")]
fn controls_of_other_libraries_are_not_written_yet() {
    encode(&form("Begin MSComctlLib.ListView V\n End"));
}

#[test]
#[should_panic(expected = "the value a new Line has for X1")]
fn a_property_that_is_always_stored_has_to_be_set() {
    encode(&form("Begin VB.Line C\n End"));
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
    // A negative number is refused: the control keeps its place in the load order, which
    // does not take the number from the others.
    assert_eq!(order(&["2", "-1", "1"]), [2, 1, 1]);
    assert_eq!(order(&["-1", "0"]), [0, 0]);
}

#[test]
fn tab_indexes_run_over_all_containers_in_load_order() {
    let inner = "Begin VB.Frame A\n Width = 0\n Height = 0\n \
                 Begin VB.Label L\n Width = 0\n Height = 0\n End\n End\n \
                 Begin VB.Timer T\n End\n \
                 Begin VB.Frame C\n TabIndex = 0\n Width = 0\n Height = 0\n End";
    let zero = [0i16; 4].iter().flat_map(|n| n.to_le_bytes()).collect::<Vec<u8>>();
    let with = |code: u8, tail: &[u8]| [&[code][..], &zero, tail].concat();
    let mut body = record(0, None, "F", 13, &[&[25, 1, 0, 2, 0][..], &CLIENT].concat());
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
#[should_panic(expected = "the Height a new ComboBox has")]
fn the_height_of_a_combo_box_has_to_be_set() {
    encode(&form(
        "Begin VB.ComboBox B\n TabIndex = 0\n Left = 0\n Top = 0\n End",
    ));
}

#[test]
#[should_panic(expected = "user-defined scale")]
fn user_defined_scales_are_not_written_yet() {
    encode(&form(" ScaleMode = 0"));
}

#[test]
#[should_panic(expected = "AutoRedraw")]
fn auto_redraw_is_not_written_yet() {
    encode(&form(" AutoRedraw = -1"));
}

#[test]
#[should_panic(expected = "menu shortcut key")]
fn menu_shortcuts_are_not_written_yet() {
    encode(&form("Begin VB.Menu M\n Shortcut = ^N\n End"));
}

#[test]
#[should_panic(expected = "names none inside an object with its own font")]
fn an_unnamed_font_on_a_form_with_a_font_is_not_resolved() {
    let lines = format!(
        "{}\n{}",
        font_block("Arial", 400, 0),
        control("Frame", "B", "TabIndex = 0")
    );
    encode(&form(&lines));
}

#[test]
#[should_panic(expected = "object-valued property block DataFormat")]
fn object_valued_blocks_are_not_written_yet() {
    encode(&form("BeginProperty DataFormat\n EndProperty"));
}
