//! Controls of other libraries and user controls of the project.

mod form_support;

use form_support::*;
use vb6_formats::frm::parse_frm;
use vb6_make::forms::tables::EXTERNAL;
use vb6_make::forms::{
    encode_form, ClientArea, Environment, ExternalControl, FormError, Persistence,
};

const VIEW: &str = "MSComctlLib.ListView";

const STREAM: Persistence = Persistence {
    stream_init: true,
    stream: false,
    property_bag: false,
};

const BUTTON_AND_ALIGNABLE: u32 = 0x9000;
const ACTIVE_WHEN_VISIBLE: u32 = 0x100;
const SIMPLE_FRAME: u32 = 0x1_0000;
const INVISIBLE: u32 = 0x400;

/// A control with a placed rectangle and a place in the tab order.
fn placed(name: &str, state: &[u8]) -> ExternalControl {
    ExternalControl {
        control: name.to_string(),
        index: None,
        class_name: VIEW.to_string(),
        misc_status: BUTTON_AND_ALIGNABLE | ACTIVE_WHEN_VISIBLE,
        link_capable: false,
        default_bound: true,
        bindable: true,
        activates_windowless: false,
        locks_in_place_active: false,
        persistence: STREAM,
        state: state.to_vec(),
    }
}

/// A control that is invisible at run time.
fn iconic(name: &str, state: &[u8]) -> ExternalControl {
    ExternalControl {
        class_name: "MSComDlg.CommonDialog".to_string(),
        misc_status: INVISIBLE,
        default_bound: false,
        bindable: false,
        ..placed(name, state)
    }
}

fn try_with(source: &str, controls: Vec<ExternalControl>) -> Result<Vec<u8>, FormError> {
    let environment = Environment {
        external_controls: controls,
        // The form's client area, which aligned controls are placed in.
        client_areas: vec![ClientArea {
            control: "F".to_string(),
            index: None,
            width: 312,
            height: 257,
        }],
        ..environment()
    };
    let form = parse_frm(source).unwrap();
    encode_form(&form, &identity(), &environment, &|_: &str| None)
}

fn body(lines: &str, controls: Vec<ExternalControl>) -> Vec<u8> {
    body_of(&try_with(&form(lines), controls).unwrap()).to_vec()
}

fn view(name: &str, lines: &str) -> String {
    format!("Begin {VIEW} {name}\n {lines}\n {POSITION}\n End")
}

/// The bindings of a control that has a data member and no bound properties.
fn bindings(member: &str) -> Vec<u8> {
    let counts = [68, 0xC6, 0xFA, 0, 0, 0, 0, 0, 0, 1, 0];
    [counts.to_vec(), text(member)].concat()
}

#[test]
fn a_control_that_takes_no_data_member_has_no_bindings() {
    let control = ExternalControl {
        default_bound: false,
        ..placed("L", &[])
    };
    let properties = [position(), vec![15, 0, 0], state(1, &[])].concat();
    assert_eq!(
        body(&view("L", "DataMember = \"m\""), vec![control]),
        body_with(&[external_record(1, None, "L", VIEW, &properties)])
    );
}

/// The block a control saves itself into.
fn state(interfaces: u8, bytes: &[u8]) -> Vec<u8> {
    let mut out = vec![45, b'L', b'B', interfaces, 0];
    out.extend((bytes.len() as u32).to_le_bytes());
    out.extend_from_slice(bytes);
    out
}

fn external_record(
    id: u8,
    index: Option<i16>,
    name: &str,
    class: &str,
    properties: &[u8],
) -> Vec<u8> {
    record(
        id,
        index,
        name,
        0xFF,
        &[text(class), properties.to_vec()].concat(),
    )
}

fn position() -> Vec<u8> {
    [&[3u8][..], &POSITION_BYTES].concat()
}

#[test]
fn a_placed_control_stores_its_class_its_place_and_its_state() {
    // Lines the container does not give the control are the control's own.
    let lines = "_ExtentX = 2355\n _Version = 393217\n View = 3\n MousePointer = 50\n \
                 BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851}\n \
                 Name = \"Arial\"\n EndProperty\n TabIndex = 0";
    let expected = external_record(
        1,
        None,
        "L",
        VIEW,
        &[position(), vec![15, 0, 0], state(1, &[9, 8, 7])].concat(),
    );
    assert_eq!(
        body(&view("L", lines), vec![placed("L", &[9, 8, 7])]),
        body_with(&[expected])
    );
}

#[test]
fn the_container_properties_are_stored_in_their_order_unless_default() {
    let lines = "ToolTipText = \"tip\"\n Cancel = -1\n Default = -1\n HelpContextID = 7\n \
                 DataMember = \"m\"\n TabStop = 0\n Tag = \"ab\"\n DragMode = 1\n Visible = 0";
    let properties = [
        position(),
        vec![7, 0],
        vec![9, 1],
        vec![11, 2, 0, b'a', 0, b'b', 0],
        vec![14, 0],
        vec![15, 0, 0],
        [vec![42], text("m")].concat(),
        state(1, &[]),
        vec![50, 7, 0, 0, 0],
        vec![55, 0xFF],
        vec![56, 0xFF],
        bindings("m"),
        [vec![74], text("tip")].concat(),
    ]
    .concat();
    assert_eq!(
        body(&view("L", lines), vec![placed("L", &[])]),
        body_with(&[external_record(1, None, "L", VIEW, &properties)])
    );

    let defaults = "ToolTipText = \"\"\n Cancel = 0\n Default = 0\n HelpContextID = 0\n \
                    DataMember = \"\"\n TabStop = -1\n Tag = \"\"\n DragMode = 0\n Visible = -1";
    // An empty data member is left out as a property and still has its bindings.
    let properties = [position(), vec![15, 0, 0], state(1, &[]), bindings("")].concat();
    assert_eq!(
        body(&view("L", defaults), vec![placed("L", &[])]),
        body_with(&[external_record(1, None, "L", VIEW, &properties)])
    );
}

#[test]
fn the_block_names_the_interfaces_the_control_offers() {
    for (stream_init, stream, property_bag, interfaces) in [
        (true, false, false, 1),
        (false, true, false, 4),
        (false, false, true, 8),
        (true, true, true, 13),
    ] {
        let control = ExternalControl {
            persistence: Persistence {
                stream_init,
                stream,
                property_bag,
            },
            ..placed("L", &[1, 2])
        };
        let properties = [position(), vec![15, 0, 0], state(interfaces, &[1, 2])].concat();
        assert_eq!(
            body(&view("L", ""), vec![control]),
            body_with(&[external_record(1, None, "L", VIEW, &properties)])
        );
    }
}

#[test]
fn a_control_that_cannot_save_itself_is_an_error() {
    let control = ExternalControl {
        persistence: Persistence::default(),
        ..placed("L", &[])
    };
    assert_eq!(
        try_with(&form(&view("L", "")), vec![control]),
        Err(FormError::NotPersistable {
            control: "L".to_string()
        })
    );
}

#[test]
fn an_invisible_control_stores_its_place_after_its_state() {
    let lines = "Begin MSComDlg.CommonDialog D\n Left = 4320\n Top = -15\n _ExtentX = 847\n End";
    let properties = [
        state(1, &[5]),
        vec![57, 0xE0, 0x10, 0, 0],
        vec![58, 0xF1, 0xFF, 0xFF, 0xFF],
    ]
    .concat();
    assert_eq!(
        body(lines, vec![iconic("D", &[5])]),
        body_with(&[external_record(
            1,
            None,
            "D",
            "MSComDlg.CommonDialog",
            &properties
        )])
    );
}

#[test]
fn an_invisible_control_without_lines_for_its_place_is_at_the_origin() {
    let lines = "Begin MSComDlg.CommonDialog D\n End";
    let properties = [state(1, &[]), vec![57, 0, 0, 0, 0], vec![58, 0, 0, 0, 0]].concat();
    assert_eq!(
        body(lines, vec![iconic("D", &[])]),
        body_with(&[external_record(
            1,
            None,
            "D",
            "MSComDlg.CommonDialog",
            &properties
        )])
    );
}

#[test]
fn the_elements_of_an_array_are_described_one_by_one() {
    let lines = format!("{}\n {}", view("L", "Index = 0"), view("L", "Index = 1"));
    let controls = vec![
        ExternalControl {
            index: Some(1),
            ..placed("L", &[11])
        },
        ExternalControl {
            index: Some(0),
            ..placed("L", &[10])
        },
    ];
    let element = |index: i16, tab: u8, byte: u8| {
        let properties = [
            [&[1u8][..], &index.to_le_bytes()].concat(),
            position(),
            vec![15, tab, 0],
            state(1, &[byte]),
        ]
        .concat();
        external_record(1, Some(index), "L", VIEW, &properties)
    };
    assert_eq!(
        body(&lines, controls),
        body_with(&[element(0, 0, 10), element(1, 1, 11)])
    );
}

#[test]
fn a_control_that_is_not_described_is_an_error() {
    let error = Err(FormError::MissingExternalControl {
        control: "L".to_string(),
    });
    assert_eq!(try_with(&form(&view("L", "")), Vec::new()), error);
    // The description of another element of the array is not this one's.
    assert_eq!(
        try_with(&form(&view("L", "Index = 2")), vec![placed("L", &[])]),
        error
    );
}

#[test]
fn only_the_control_knows_its_size() {
    for (given, missing) in [("Width = 100", "Height"), ("Height = 100", "Width")] {
        let lines = format!("Begin {VIEW} L\n {given}\n End");
        assert_eq!(
            try_with(&form(&lines), vec![placed("L", &[])]),
            Err(FormError::MissingProperty {
                control: "L".to_string(),
                property: missing.to_string()
            })
        );
    }
}

#[test]
fn the_container_refuses_its_own_bad_values() {
    for (lines, property, value) in [
        ("Width = -15", "Width", "-15"),
        ("TabIndex = -1", "TabIndex", "-1"),
        ("Visible = x", "Visible", "x"),
    ] {
        let source = form(&format!(
            "Begin {VIEW} L\n Width = 100\n Height = 100\n {lines}\n End"
        ));
        assert_eq!(
            try_with(&source, vec![placed("L", &[])]),
            Err(FormError::Refused {
                control: "L".to_string(),
                property: property.to_string(),
                value: value.to_string()
            })
        );
    }
}

/// The records of two controls of one form, A loaded before B, the first as given.
fn a_then_b(first: ExternalControl) -> Vec<u8> {
    let lines = format!("{}\n {}", view("A", ""), view("B", ""));
    body(&lines, vec![first, placed("B", &[2])])
}

fn ordered(a_is_last: bool) -> Vec<u8> {
    let of = |id: u8, name: &str, tab: u8, byte: u8| {
        let properties = [position(), vec![15, tab, 0], state(1, &[byte])].concat();
        external_record(id, None, name, VIEW, &properties)
    };
    let (a, b) = (of(1, "A", 0, 1), of(2, "B", 1, 2));
    if a_is_last {
        // Control numbers go by name, so they stay with their controls.
        body_with(&[of(2, "B", 1, 2), of(1, "A", 0, 1)])
    } else {
        body_with(&[a, b])
    }
}

#[test]
fn a_control_without_a_window_follows_those_with_one() {
    let base = placed("A", &[1]);
    // Status, whether it asks to do without a window, whether it locks itself
    // active, and whether it then comes last.
    let cases = [
        // Active when visible, with a window of its own.
        (base.misc_status, false, false, false),
        // Active when visible, but asking to do without a window.
        (base.misc_status, true, false, true),
        // Not activated as the form loads, whatever it would ask for.
        (BUTTON_AND_ALIGNABLE, false, false, true),
        (BUTTON_AND_ALIGNABLE, true, false, true),
        // Locking itself active activates it, with or without a window.
        (BUTTON_AND_ALIGNABLE, false, true, false),
        (BUTTON_AND_ALIGNABLE, true, true, true),
        // A simple frame is activated and always has a window.
        (BUTTON_AND_ALIGNABLE | SIMPLE_FRAME, false, false, false),
        (BUTTON_AND_ALIGNABLE | SIMPLE_FRAME, true, false, false),
        (base.misc_status | SIMPLE_FRAME, true, false, false),
    ];
    for (misc_status, activates_windowless, locks_in_place_active, last) in cases {
        let first = ExternalControl {
            misc_status,
            activates_windowless,
            locks_in_place_active,
            ..base.clone()
        };
        assert_eq!(first.has_window(), !last, "{misc_status:#x}");
        assert_eq!(a_then_b(first), ordered(last), "{misc_status:#x}");
    }
}

#[test]
fn an_aligned_control_takes_the_width_of_the_form() {
    let properties = [
        vec![3, 0, 0, 0, 0, 0x48, 0x12, 0xEF, 1],
        vec![15, 0, 0],
        state(1, &[]),
        vec![59, 1],
    ]
    .concat();
    assert_eq!(
        body(&view("L", "Align = 1"), vec![placed("L", &[])]),
        body_with(&[external_record(1, None, "L", VIEW, &properties)])
    );
}

/// The stored form of a data format of type `format_type` with the format `format`.
fn data_format(format_type: u32, format: &str) -> Vec<u8> {
    let wide: Vec<u8> = format.encode_utf16().flat_map(u16::to_le_bytes).collect();
    let mut out = vec![41, 0x50, 0x38, 0x26, 0x6B, 2, 0, 6, 0];
    let numbers = [format_type, 0, 0, wide.len() as u32 / 2, 0, 0, 0, 0];
    out.extend(numbers.iter().flat_map(|n| n.to_le_bytes()));
    out.extend(wide);
    // No `LCID` line: the object keeps no locale of its own.
    out.extend(0u32.to_le_bytes());
    out.extend(0u32.to_le_bytes());
    out
}

#[test]
fn a_data_format_block_is_stored_before_the_bindings() {
    let lines = "DataMember = \"m\"\n \
                 BeginProperty DataFormat \n Type = 1\n Format = \"0\"\n EndProperty";
    let properties = [
        position(),
        vec![15, 0, 0],
        data_format(1, "0"),
        [vec![42], text("m")].concat(),
        state(1, &[]),
        bindings("m"),
    ]
    .concat();
    assert_eq!(
        body(&view("L", lines), vec![placed("L", &[])]),
        body_with(&[external_record(1, None, "L", VIEW, &properties)])
    );
}

#[test]
fn the_data_format_a_control_of_another_library_has_anyway_is_general() {
    let lines = "BeginProperty DataFormat \n Type = 0\n Format = \"\"\n EndProperty";
    let plain = [position(), vec![15, 0, 0], state(1, &[])].concat();
    assert_eq!(
        body(&view("L", lines), vec![placed("L", &[])]),
        body_with(&[external_record(1, None, "L", VIEW, &plain)])
    );
}

#[test]
fn a_data_bindings_block_is_left_to_the_control() {
    let lines = "BeginProperty DataBindings \n BindingCount = 1\n \
                 BeginProperty Binding1 \n DataField = \"a\"\n EndProperty\n EndProperty";
    let plain = [position(), vec![15, 0, 0], state(1, &[])].concat();
    assert_eq!(
        body(&view("L", lines), vec![placed("L", &[])]),
        body_with(&[external_record(1, None, "L", VIEW, &plain)])
    );
}

#[test]
fn data_bindings_are_not_read_by_a_control_without_bindable_properties() {
    let lines = "BeginProperty DataBindings \n BindingCount = 0\n EndProperty";
    let control = ExternalControl {
        default_bound: false,
        bindable: false,
        ..placed("L", &[])
    };
    let properties = [position(), vec![15, 0, 0], state(1, &[])].concat();
    assert_eq!(
        body(&view("L", lines), vec![control]),
        body_with(&[external_record(1, None, "L", VIEW, &properties)])
    );
}

#[test]
fn the_class_is_named_as_the_component_spells_it() {
    let lines = format!("Begin mscomctllib.LISTVIEW L\n {POSITION}\n End");
    let properties = [position(), vec![15, 0, 0], state(1, &[])].concat();
    assert_eq!(
        body(&lines, vec![placed("L", &[])]),
        body_with(&[external_record(1, None, "L", VIEW, &properties)])
    );
}

/// The properties of the container's table that a control is given, of those that can
/// be stored.
fn offered(misc_status: u32, link_capable: bool, default_bound: bool, bindable: bool) -> String {
    let control = ExternalControl {
        misc_status,
        link_capable,
        default_bound,
        bindable,
        ..placed("L", &[])
    };
    EXTERNAL
        .properties
        .iter()
        .filter(|p| control.has(p.name))
        .map(|p| p.name)
        .collect::<Vec<_>>()
        .join(" ")
}

#[test]
fn the_status_and_the_interface_decide_the_container_properties() {
    let plain = "Index Left Visible DragMode DragIcon Tag TabStop TabIndex OleObjectBlob \
                 HelpContextID Bindings WhatsThisHelpID CausesValidation ToolTipText";
    assert_eq!(offered(0, false, false, false), plain);
    // Being bindable without a default bound property gives nothing that is stored.
    assert_eq!(offered(0, false, false, true), plain);
    // Status bits the container has no property for.
    assert_eq!(offered(0x1_00DF, false, false, false), plain);
    assert_eq!(
        offered(0, true, false, false),
        "Index Left Visible DragMode DragIcon Tag TabStop TabIndex OleObjectBlob \
         HelpContextID LinkTimeout LinkTopic LinkItem LinkMode Bindings WhatsThisHelpID \
         CausesValidation ToolTipText"
    );
    assert_eq!(
        offered(0, false, true, true),
        "Index Left Visible DragMode DragIcon Tag TabStop TabIndex DataFormat DataMember \
         OleObjectBlob HelpContextID DataField DataSource Bindings WhatsThisHelpID \
         CausesValidation ToolTipText"
    );
    // Acts like a button.
    assert_eq!(
        offered(0x1000, false, false, false),
        "Index Left Visible DragMode DragIcon Tag TabStop TabIndex OleObjectBlob \
         HelpContextID Default Cancel Bindings WhatsThisHelpID CausesValidation ToolTipText"
    );
    // Alignable.
    assert_eq!(
        offered(0x8000, false, false, false),
        "Index Left Visible DragMode DragIcon Tag TabStop TabIndex OleObjectBlob \
         HelpContextID Align Negotiate Bindings WhatsThisHelpID CausesValidation ToolTipText"
    );
    // Cannot be activated: no place in the tab order.
    assert_eq!(
        offered(0x4000, false, false, false),
        "Index Left Visible DragMode DragIcon Tag OleObjectBlob Bindings WhatsThisHelpID \
         ToolTipText"
    );
    // A label keeps its place in the tab order, and is no button even if it says so.
    let label = "Index Left Visible DragMode DragIcon Tag TabIndex OleObjectBlob Bindings \
                 WhatsThisHelpID ToolTipText";
    assert_eq!(offered(0x2000, false, false, false), label);
    assert_eq!(offered(0x3000, false, false, false), label);
    // Invisible at run time, whatever else it says.
    let invisible = "Index Tag OleObjectBlob IconLeft IconTop Bindings";
    assert_eq!(offered(0x400, false, false, false), invisible);
    assert_eq!(offered(0xF400, false, false, false), invisible);
    assert_eq!(
        offered(0x400, true, true, true),
        "Index Tag DataFormat DataMember OleObjectBlob IconLeft IconTop LinkTimeout \
         LinkTopic LinkItem LinkMode DataField DataSource Bindings"
    );
}

#[test]
fn every_container_property_is_stored_in_table_order() {
    let lines = "CausesValidation = 0\n WhatsThisHelpID = 9\n DataSource = \"d\"\n \
                 DataField = \"f\"\n LinkMode = 2\n LinkItem = \"i\"\n LinkTopic = \"a|t\"\n \
                 LinkTimeout = 60\n Negotiate = -1\n Align = 1";
    let control = ExternalControl {
        link_capable: true,
        ..placed("L", &[])
    };
    let properties = [
        vec![3, 0, 0, 0, 0, 0x48, 0x12, 0xEF, 1],
        vec![15, 0, 0],
        state(1, &[]),
        vec![59, 1],
        vec![60, 0xFF],
        vec![61, 60, 0],
        [vec![62], text("a|t")].concat(),
        [vec![63], text("i")].concat(),
        vec![64, 2],
        [vec![66], text("f")].concat(),
        [vec![67], text("d")].concat(),
        vec![70, 9, 0, 0, 0],
        vec![72, 0],
    ]
    .concat();
    let lines = body(&view("L", lines), vec![control]);
    assert_eq!(
        lines,
        body_with(&[external_record(1, None, "L", VIEW, &properties)])
    );
}

#[test]
fn what_follows_a_label_in_an_external_control_that_holds_none_is_moved() {
    let lines = "Begin VB.Label M\n Left = 30\n Top = 60\n Width = 1000\n Height = 500\n End";
    let output = try_with(&form(&view("L", lines)), vec![placed("L", &[])]).unwrap();
    // The view is at 8, 20 pixels; the label read inside it was at 2, 5 and is
    // now one of the form's controls at 10, 25, its size in whole pixels.
    let label = record(2, None, "M", 1, &[5, 150, 0, 44, 1, 237, 3, 248, 1, 18, 1, 0]);
    let alone = try_with(&form(&view("L", "")), vec![placed("L", &[])]).unwrap();
    let view_record = &body_of(&alone)[form_record(&[], &[]).len() + 1..body_of(&alone).len() - 2];
    assert_eq!(body_of(&output), body_with(&[view_record.to_vec(), label]));
}

#[test]
fn an_external_control_refuses_what_a_built_in_one_does_of_the_shared_lines() {
    let control = || ExternalControl {
        link_capable: true,
        ..placed("V", &[])
    };
    // The description is that of the element the line names.
    for (lines, property, value) in [
        ("LinkTopic = \"t\"", "LinkTopic", "\"t\""),
        ("LinkMode = 1", "LinkMode", "1"),
        ("Index = -2", "Index", "-2"),
    ] {
        assert_eq!(
            {
                let index = (property == "Index").then_some(-2);
                let described = ExternalControl { index, ..control() };
                try_with(&form(&view("V", lines)), vec![described])
            },
            Err(FormError::Refused {
                control: "V".to_string(),
                property: property.to_string(),
                value: value.to_string(),
            }),
            "{lines}"
        );
    }
}

#[test]
fn a_moved_control_with_a_window_takes_whole_pixels() {
    let holder = "Left = 120\n Top = 240\n Width = 1215\n Height = 495";
    let inner = format!("Begin {VIEW} L\n Width = 1507\n Height = 892\n End");
    let source = format!("Begin VB.CommandButton P\n {holder}\n {inner}\n End");
    let output = try_with(&form(&source), vec![placed("L", &[])]).unwrap();

    // The record of the only control of a form, renumbered.
    let only = |source: String, id: u8| {
        let output = try_with(&form(&source), vec![placed("L", &[])]).unwrap();
        let body = body_of(&output);
        let mut record = body[form_record(&[], &[]).len() + 1..body.len() - 2].to_vec();
        record[4] = id;
        record
    };
    // The button is at 8, 20 pixels, and the control read inside it, 100 by 74
    // pixels, goes from the origin to there.
    let flat = format!(
        "Begin {VIEW} L\n Left = 120\n Top = 240\n Width = 1500\n Height = 888\n End"
    );
    let mut view = only(flat, 2);
    // It comes after the button in the tab order.
    let tab = view.windows(3).position(|w| w == [15, 0, 0]).unwrap();
    view[tab + 1] = 1;
    let button = only(format!("Begin VB.CommandButton P\n {holder}\n End"), 1);
    assert_eq!(body_of(&output), body_with(&[view, button]));
}

#[test]
fn a_control_with_a_window_that_stays_where_it_is_keeps_its_numbers() {
    let inner = format!("Begin {VIEW} L\n Width = 1507\n Height = 892\n End");
    let source = format!("Begin VB.CommandButton P\n {inner}\n End");
    let output = try_with(&form(&source), vec![placed("L", &[])]).unwrap();
    // Four 16-bit numbers: left, top, width and height as read.
    let numbers = [3, 0, 0, 0, 0, 0xE3, 0x05, 0x7C, 0x03];
    assert!(body_of(&output).windows(9).any(|w| w == numbers));
}
