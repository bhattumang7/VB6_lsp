//! Values the individual classes refuse, and settings that change what is stored.

mod form_support;

use form_support::*;
use vb6_make::forms::{encode_form, ClientArea, FormError, ListWindow};

fn refused(control: &str, property: &str, value: &str) -> Result<Vec<u8>, FormError> {
    Err(FormError::Refused {
        control: control.into(),
        property: property.into(),
        value: value.into(),
    })
}

/// A form with one control of this class, named `C`, with these lines.
fn with_line(class: &str, lines: &str) -> Result<Vec<u8>, FormError> {
    let lines = format!("{lines}\n TabIndex = 0");
    let mut environment = environment();
    environment.list_windows = vec![ListWindow {
        control: "C".into(),
        index: None,
        height: 41,
        minimum_height: 0,
    }];
    let source = form(&control(class, "C", &lines));
    let form = vb6_formats::frm::parse_frm(&source).unwrap();
    encode_form(&form, &identity(), &environment, &|_: &str| None)
}

/// The record of that control: its position under the code its class gives it,
/// then `properties`.
fn only_control(type_code: u8, position: u8, properties: &[u8]) -> Vec<u8> {
    let properties = [&[position][..], &POSITION_BYTES, properties].concat();
    body_with(&[record(1, None, "C", type_code, &properties)])
}

#[test]
fn a_password_is_hidden_behind_one_character() {
    let output = with_line("TextBox", "PasswordChar = \"*\"").unwrap();
    let expected = only_control(2, 4, &[&[18, 0, 0, 34][..], &text("*")].concat());
    assert_eq!(body_of(&output), expected);
    assert!(with_line("TextBox", "PasswordChar = \" \"").is_ok());
    assert!(with_line("TextBox", "PasswordChar = \"\"").is_ok());
    // A tab is white space, a letter and a digit are printable.
    for value in ["\"\t\"", "\"a\"", "\"7\""] {
        assert!(with_line("TextBox", &format!("PasswordChar = {value}")).is_ok());
    }
    // The text ends at its first NUL.
    let output = with_line("TextBox", "PasswordChar = \"*\u{0}*\"").unwrap();
    assert_eq!(body_of(&output), expected);
    for value in ["\"**\"", "\"\u{1}\"", "\"\u{7F}\""] {
        assert_eq!(
            with_line("TextBox", &format!("PasswordChar = {value}")),
            refused("C", "PasswordChar", value)
        );
    }
}

#[test]
fn the_length_of_a_text_fits_16_bits() {
    let output = with_line("TextBox", "MaxLength = 65535").unwrap();
    let expected = only_control(2, 4, &[18, 0, 0, 37, 0xFF, 0xFF, 0, 0]);
    assert_eq!(body_of(&output), expected);
    for value in ["65536", "-1"] {
        assert_eq!(
            with_line("TextBox", &format!("MaxLength = {value}")),
            refused("C", "MaxLength", value)
        );
    }
}

#[test]
fn the_interval_of_a_timer_fits_16_bits() {
    let timer = |value: &str| {
        encode_with(
            &form(&format!("Begin VB.Timer C\n Interval = {value}\n End")),
            &[],
        )
    };
    let body = body_with(&[record(1, None, "C", 11, &[3, 0xFF, 0xFF, 0, 0, 7, 0, 0, 0, 0, 8, 0, 0, 0, 0])]);
    assert_eq!(body_of(&timer("65535").unwrap()), body);
    for value in ["65536", "-1"] {
        assert_eq!(timer(value), refused("C", "Interval", value));
    }
}

#[test]
fn a_list_has_no_negative_number_of_columns() {
    assert_eq!(
        with_line("ListBox", "Columns = -1"),
        refused("C", "Columns", "-1")
    );
}

#[test]
fn a_list_of_check_boxes_selects_one_entry_at_a_time() {
    let both = with_line("ListBox", "MultiSelect = 2\n Style = 1").unwrap();
    let style = with_line("ListBox", "Style = 1").unwrap();
    assert_eq!(both, style);
    assert_eq!(body_of(&both), only_control(8, 4, &[17, 0, 0, 51, 1]));
    let plain = with_line("ListBox", "MultiSelect = 2\n Style = 0").unwrap();
    assert_eq!(body_of(&plain), only_control(8, 4, &[17, 0, 0, 29, 2]));
}

#[test]
fn a_scale_of_the_designers_own_cannot_divide_by_zero() {
    for (property, value) in [("ScaleWidth", "0"), ("ScaleHeight", "0")] {
        let line = format!("{property} = {value}");
        assert_eq!(with_line("PictureBox", &line), refused("C", property, value));
        // Also with another scale mode, and on the form itself.
        let lines = format!(" {line}\n ScaleMode = 3");
        assert_eq!(
            encode_with(&form(&lines), &[]),
            refused("F", property, value)
        );
    }
}

#[test]
fn a_unit_too_close_to_zero_is_refused() {
    let with_area = |width: i32, value: &str| {
        let mut environment = environment();
        environment.client_areas = vec![ClientArea {
            control: "F".into(),
            index: None,
            width,
            height: 100,
        }];
        let source = form(&format!(" ScaleMode = 3\n ScaleWidth = {value}"));
        let form = vb6_formats::frm::parse_frm(&source).unwrap();
        encode_form(&form, &identity(), &environment, &|_: &str| None)
    };
    let ordinary = encode(&form(" ScaleMode = 3"));
    assert_eq!(with_area(300, "300"), Ok(ordinary));
    // An empty window makes the unit zero.
    assert_eq!(with_area(0, "300"), refused("F", "ScaleWidth", "300"));
    // 4500 twips over ten thousand million units.
    assert_eq!(with_area(300, "1E10"), refused("F", "ScaleWidth", "1E10"));
    // Without the window neither can be judged.
    let missing = Err(FormError::MissingClientArea {
        control: "F".into(),
    });
    assert_eq!(
        encode_with(&form(" ScaleMode = 3\n ScaleWidth = 1E10"), &[]),
        missing
    );
    assert_eq!(
        encode_with(
            &form(
                "Begin VB.PictureBox C\n ScaleWidth = 10\n ScaleMode = 3\n Width = 60\n \
                 Height = 600\n TabIndex = 0\n End"
            ),
            &[]
        ),
        Err(FormError::MissingClientArea {
            control: "C".into()
        })
    );
}

#[test]
fn a_document_scrolls_by_twelve_twips_or_more() {
    let document = |lines: &str| {
        let source = format!(
            "VERSION 5.00\nBegin VB.UserDocument U\n ClientWidth = 4800\n \
             ClientHeight = 3600\n{lines}\nEnd\n"
        );
        encode_with(&source, &[])
    };
    for property in ["HScrollSmallChange", "VScrollSmallChange"] {
        assert_eq!(
            document(&format!(" {property} = 11")),
            refused("U", property, "11")
        );
        document(&format!(" {property} = 12")).unwrap();
        // Pixels are 15 twips across and 12 down.
        let lines = format!(" {property} = 0.5\n ScaleMode = 3");
        assert_eq!(document(&lines), refused("U", property, "0.5"));
        assert!(document(&format!(" {property} = 1\n ScaleMode = 3")).is_ok());
    }
}

#[test]
fn the_icon_of_a_document_is_an_icon_or_nothing() {
    let source = "VERSION 5.00\nBegin VB.UserDocument U\n Icon = \"F.frx\":0000\nEnd\n";
    // A companion entry: its length, the picture's marker and length, a bitmap.
    let bytes = [
        10u32.to_le_bytes().as_slice(),
        b"lt\0\0",
        &2u32.to_le_bytes(),
        b"BM",
    ]
    .concat();
    assert_eq!(
        encode_with(source, &bytes),
        refused("U", "Icon", "\"F.frx\":0000")
    );
}

#[cfg(windows)]
#[test]
fn a_scale_without_its_window_needs_room_inside_the_border() {
    let picture = |lines: &str| {
        let lines = format!("{lines}\n ScaleMode = 3\n TabIndex = 0");
        encode_with(&form(&format!("Begin VB.PictureBox C\n{lines}\nEnd")), &[])
    };
    let missing = Err(FormError::MissingClientArea {
        control: "C".into(),
    });
    // Four border pixels of 15 twips leave nothing of 67 twips, and one pixel of 68.
    assert_eq!(picture(" ScaleWidth = 10\n Width = 67"), missing);
    picture(" ScaleWidth = 10\n Width = 68").unwrap();
    // 12 twips per pixel down.
    assert_eq!(picture(" ScaleHeight = 10\n Height = 53"), missing);
    picture(" ScaleHeight = 10\n Height = 54").unwrap();
    // A control that gives no size has its class's, 80 by 32 pixels.
    picture(" ScaleWidth = 10\n ScaleHeight = 10").unwrap();
    // One pixel of 15 twips holds at most fifteen million units.
    picture(" ScaleWidth = 1.4E7\n Width = 75").unwrap();
    assert_eq!(picture(" ScaleWidth = 1.6E7\n Width = 75"), missing);
}

#[test]
fn a_form_scale_without_its_window_needs_its_client_area() {
    let source = |lines: &str| {
        format!("VERSION 5.00\nBegin VB.Form F\n{lines}\n ScaleMode = 3\n ScaleWidth = 10\nEnd\n")
    };
    let missing = Err(FormError::MissingClientArea {
        control: "F".into(),
    });
    for lines in [
        " ClientHeight = 3600",
        " ClientWidth = 4800",
        " ClientWidth = 4800\n ClientHeight = 0",
        " ClientWidth = 7\n ClientHeight = 3600",
    ] {
        assert_eq!(encode_with(&source(lines), &[]), missing);
    }
}

#[test]
fn the_decimal_symbol_of_the_locale_is_read_as_the_point() {
    let with_symbol = |symbol: char, lines: &str| {
        let mut environment = environment();
        environment.decimal_symbol = symbol;
        let source = form(lines);
        let form = vb6_formats::frm::parse_frm(&source).unwrap();
        encode_form(&form, &identity(), &environment, &|_: &str| None)
    };
    let expected = encode(&form(" ScaleMode = 0\n ScaleLeft = 1.5"));
    for value in ["1.5", "1,5", "1,5,7", "1,5.7"] {
        let lines = format!(" ScaleMode = 0\n ScaleLeft = {value}");
        assert_eq!(with_symbol(',', &lines), Ok(expected.clone()), "{value}");
    }
    // A second point is not read, and where the point is the symbol a comma is not.
    for (symbol, value) in [(',', "1.5.7"), ('.', "1,5")] {
        let lines = format!(" ScaleMode = 0\n ScaleLeft = {value}");
        assert_eq!(with_symbol(symbol, &lines), refused("F", "ScaleLeft", value));
    }
    let font = |size: &str| {
        format!(
            "BeginProperty Font\n Name = \"Arial\"\n Size = {size}\n Charset = 0\n \
             Weight = 400\n Underline = 0\n Italic = 0\n Strikethrough = 0\n EndProperty"
        )
    };
    let expected = encode(&form(&font("8.25")));
    assert_eq!(with_symbol(',', &font("8,25")), Ok(expected.clone()));
    assert_eq!(with_symbol(',', &font("8.25")), Ok(expected));
    assert_eq!(
        with_symbol(',', &font("8.2.5")),
        refused("F", "Size", "8.2.5")
    );
}
