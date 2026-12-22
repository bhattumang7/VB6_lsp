//! Menu shortcut keys in the compiled form data.

mod form_support;

use form_support::*;
use vb6_make::forms::{shortcut, FormError};

fn shortcut_of(text: &[u8]) -> Option<i16> {
    shortcut::number(text, &latin_capitals())
}

#[test]
fn control_with_a_letter() {
    for (number, letter) in (b'A'..=b'Z').enumerate() {
        let number = number as i16 + 1;
        assert_eq!(shortcut_of(&[b'^', letter]), Some(number));
        assert_eq!(
            shortcut_of(&[b'^', letter.to_ascii_lowercase()]),
            Some(number)
        );
    }
}

#[test]
fn function_keys_alone_and_with_control_and_shift() {
    let keys = [1, 2, 3, 4, 5, 6, 7, 8, 9, 11, 12];
    for (prefix, first) in [("", 27), ("^", 39), ("+", 51), ("+^", 63), ("^+", 63)] {
        for key in keys {
            let text = format!("{prefix}{{F{key}}}");
            assert_eq!(
                shortcut_of(text.as_bytes()),
                Some(first + key - 1),
                "{text}"
            );
        }
    }
    assert_eq!(shortcut_of(b"{f12}"), Some(38));
}

#[test]
fn editing_keys() {
    for (text, number) in [
        ("^{INSERT}", 75),
        ("+{insert}", 76),
        ("{DEL}", 77),
        ("{DELETE}", 77),
        ("+{DEL}", 78),
        ("+{Delete}", 78),
        ("%{BS}", 79),
        ("%{BKSP}", 79),
        ("%{BACKSPACE}", 79),
    ] {
        assert_eq!(shortcut_of(text.as_bytes()), Some(number), "{text}");
    }
}

#[test]
fn spellings_that_name_no_shortcut() {
    for text in [
        "",
        "A",
        "^",
        "^^",
        "++",
        "^1",
        "^AB",
        "+A",
        "{F10}",
        "{F13}",
        "^{F10}",
        "{INSERT}",
        "+^{INSERT}",
        "^{DEL}",
        "{BS}",
        "%{F4}",
        "x{F1}",
        "1",
    ] {
        assert_eq!(shortcut_of(text.as_bytes()), None, "{text}");
    }
}

#[test]
fn letters_outside_ascii() {
    // Few of the other letters have a number low enough to be a shortcut.
    assert_eq!(shortcut_of(&[b'^', 0x9A]), Some(74));
    assert_eq!(shortcut_of(&[b'^', 0x8C]), Some(76));
    assert_eq!(shortcut_of(&[b'^', 0x9E]), Some(78));
    assert_eq!(shortcut_of(&[b'^', 0x83]), Some(67));
    assert_eq!(shortcut_of(&[b'^', 0xE9]), None);
}

fn menu(shortcut: &str) -> String {
    form(&format!(
        "Begin VB.Menu M\n Caption = \"c\"\n Shortcut = {shortcut}\n End"
    ))
}

#[test]
fn a_menu_stores_the_number_of_its_shortcut() {
    let mut properties = vec![3];
    properties.extend(text("c"));
    properties.extend([8, 37, 0]);
    let mut body = form_record(&[], &[]);
    body.push(5);
    body.extend(record(1, None, "M", 19, &properties));
    body.extend([3, 4]);
    assert_eq!(body_of(&encode(&menu("{F11}"))), body);

    let at = body.len() - 5;
    body[at] = 63;
    assert_eq!(body_of(&encode(&menu("+^{F1}"))), body);
}

#[test]
fn a_menu_refuses_a_shortcut_that_does_not_exist() {
    assert_eq!(
        encode_with(&menu("{F10}"), &[]),
        Err(FormError::Refused {
            control: "M".to_string(),
            property: "Shortcut".to_string(),
            value: "{F10}".to_string(),
        })
    );
}

#[test]
fn a_shortcut_is_spelled_without_blanks() {
    for spelling in ["+^ {F1}", "^ A", "+ {DEL}"] {
        assert_eq!(
            encode_with(&menu(spelling), &[]),
            Err(FormError::Refused {
                control: "M".to_string(),
                property: "Shortcut".to_string(),
                value: spelling.to_string(),
            })
        );
    }
    // A comment after the spelling is no part of it.
    assert_eq!(
        encode_with(&menu("+^{F1}   'Ctrl+Shift+F1"), &[]),
        encode_with(&menu("+^{F1}"), &[])
    );
}

#[test]
fn the_letters_of_ctrl_are_those_of_the_code_page() {
    // In Windows-1251 the byte 0xE0 is a small letter whose capital is 0xC0, and 0xB8
    // one whose capital is 0xA8.
    let mut capitals = [None; 256];
    capitals[0xE0] = Some(0xC0);
    capitals[0xB8] = Some(0xA8);
    assert_eq!(shortcut::number(&[b'^', 0xB8], &capitals), None);
    assert_eq!(shortcut::number(&[b'^', 0xE0], &capitals), None);
    capitals[b'a' as usize] = Some(b'A');
    assert_eq!(shortcut::number(b"^a", &capitals), Some(1));
    assert_eq!(shortcut::number(b"^b", &capitals), None);
}
