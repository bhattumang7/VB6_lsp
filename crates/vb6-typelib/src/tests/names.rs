use super::*;
use encoding_rs::{SHIFT_JIS, WINDOWS_1252};

#[test]
fn case_makes_no_difference() {
    for (a, b) in [("Widget", "WIDGET"), ("Ärger", "äRGER"), ("_Name", "_name"), ("", "")] {
        assert!(same_text(a, b), "{a} {b}");
        assert!(same_identifier(a, b, WINDOWS_1252), "{a} {b}");
        assert!(same_library_name(a, b, WINDOWS_1252), "{a} {b}");
    }
}

#[test]
fn other_letters_are_other_names() {
    for (a, b) in [("Widget", "Gadget"), ("Widget", "Widgets"), ("resume", "résumé"), ("_a", "a"), ("", "a")] {
        assert!(!same_text(a, b), "{a} {b}");
        assert!(!same_identifier(a, b, WINDOWS_1252), "{a} {b}");
        assert!(!same_library_name(a, b, WINDOWS_1252), "{a} {b}");
    }
}

/// Text that compares equal is one name only when it hashes the same too.
#[cfg(windows)]
#[test]
fn a_name_that_hashes_differently_is_another_name() {
    // A sharp s and its two-letter spelling.
    assert!(same_text("Straße", "Strasse"));
    assert!(!same_identifier("Straße", "Strasse", WINDOWS_1252));
    assert!(!same_library_name("Straße", "Strasse", WINDOWS_1252));
    // Hiragana and katakana, and a full-width letter.
    for (a, b) in [("\u{3042}", "\u{30a2}"), ("\u{ff21}", "A")] {
        assert!(same_text(a, b), "{a} {b}");
        assert!(!same_identifier(a, b, SHIFT_JIS), "{a} {b}");
        assert!(!same_library_name(a, b, SHIFT_JIS), "{a} {b}");
    }
}
