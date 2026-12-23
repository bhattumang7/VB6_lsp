//! `RightToLeft` counts only on a system with right-to-left language support.

mod form_support;

use form_support::*;
use vb6_make::forms::Environment;

const LINE: &str = "RightToLeft = -1 'True";

fn on_system(right_to_left: bool, source: &str) -> Vec<u8> {
    let system = Environment {
        right_to_left,
        ..environment()
    };
    encode_on(&system, source, &[]).unwrap()
}

/// `with` is `without` with the property inserted into one record, whose length
/// and the length of the whole data grow by it.
fn assert_property_added(with: &[u8], without: &[u8], code: u8, record_start: usize) {
    let dword = |b: &[u8], at: usize| u32::from_le_bytes(b[at..at + 4].try_into().unwrap());
    assert_eq!(with.len(), without.len() + 2);
    let mut with = with.to_vec();
    for at in [89, record_start] {
        assert_eq!(dword(&with, at), dword(without, at) + 2);
        with[at..at + 4].copy_from_slice(&without[at..at + 4]);
    }
    let at = with
        .iter()
        .zip(without)
        .position(|(a, b)| a != b)
        .expect("a difference");
    assert_eq!(with[at..at + 2], [code, 0xFF]);
    with.drain(at..at + 2);
    assert_eq!(with, without);
}

/// Where the form's own record starts, and where that of its first control does.
fn record_starts(output: &[u8]) -> [usize; 2] {
    let form = 93;
    let length = u32::from_le_bytes(output[form..form + 4].try_into().unwrap());
    // The marker between the form and its first control.
    [form, form + (length & 0x7FFF_FFFF) as usize + 1]
}

#[test]
fn a_control_stores_it_only_with_the_support() {
    for (class, code) in [
        ("PictureBox", 61),
        ("Label", 41),
        ("TextBox", 50),
        ("Frame", 31),
        ("CommandButton", 33),
        ("CheckBox", 36),
        ("OptionButton", 33),
        ("ComboBox", 46),
        ("ListBox", 47),
        ("HScrollBar", 25),
        ("VScrollBar", 25),
        ("Data", 41),
    ] {
        // A list box of whole lines takes its height from its window.
        let base = if class == "ListBox" {
            "IntegralHeight = 0 'False\n "
        } else {
            ""
        };
        let block = |line: &str| form(&control(class, "C", &format!("{base}{line}")));
        let without = block("");
        let with = block(LINE);
        let plain = on_system(false, &without);
        assert_eq!(on_system(false, &with), plain, "{class}");
        assert_eq!(on_system(true, &without), plain, "{class}");
        let off = block("RightToLeft = 0 'False");
        assert_eq!(on_system(true, &off), plain, "{class}");
        let start = record_starts(&plain)[1];
        assert_property_added(&on_system(true, &with), &plain, code, start);
    }
}

#[test]
fn a_form_stores_it_only_with_the_support() {
    let without = form("");
    let with = form(LINE);
    let plain = on_system(false, &without);
    assert_eq!(on_system(false, &with), plain);
    assert_eq!(on_system(true, &without), plain);
    let start = record_starts(&plain)[0];
    assert_property_added(&on_system(true, &with), &plain, 69, start);
}

#[test]
fn a_value_that_is_no_boolean_is_refused_without_the_support_too() {
    let source = form(&control("Label", "C", "RightToLeft = \"x\""));
    let refusals = [false, true].map(|right_to_left| {
        let system = Environment {
            right_to_left,
            ..environment()
        };
        encode_on(&system, &source, &[])
    });
    assert!(refusals[0].is_err());
    assert_eq!(refusals[0], refusals[1]);
}
