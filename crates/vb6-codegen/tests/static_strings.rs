//! Assignment to a `Static` `String`. The value is made as for any `String`
//! variable and stored through the procedure's static block: a string made by
//! the statement is moved in, one held elsewhere is copied.

mod common;

use common::{bytes, lower};

const PROCEDURES: &str = "Function H() As String\nEnd Function\nFunction L() As Long\nEnd Function\n";

#[track_caller]
fn check(statics: &str, cases: &[(&str, &str)]) {
    for (statement, expected) in cases {
        let source = format!(
            "{PROCEDURES}Sub S()\n{statics}\nDim s As String, n As Long, w As Variant, \
             fx As String * 3, a(2) As String\n{statement}\nEnd Sub\n"
        );
        let lowered = lower(&source);
        assert!(lowered.result.is_ok(), "{statement}: {:?}", lowered.result.as_ref().err());
        let code = lowered.module().procs.last().expect("S").code.to_vec();
        assert_eq!(code, bytes(expected), "{statement}");
    }
}

#[test]
fn a_made_string_is_moved_in() {
    check(
        "Static x As String",
        &[
            ("x = CStr(n)", "6c 74 ff fb fe 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = (CStr(n))", "6c 74 ff fb fe 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = n", "6c 74 ff fb fe 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = L()", "5e 00 00 00 00 fb fe 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = s & \"a\"", "6c 78 ff 1b 00 00 2a 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = x & s", "5f 08 00 04 00 8a 00 00 6c 78 ff 2a 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = w", "04 64 ff fc 02 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = CStr(w)", "04 64 ff fc 4b 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = fx", "04 5e ff 33 03 00 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = H()", "0b 00 00 00 00 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = Chr$(1)", "f5 01 00 00 00 0b 00 00 04 00 5f 08 00 04 00 fd 87 00 00 14"),
            ("x = UCase$(s)", "6c 78 ff 0b 00 00 04 00 5f 08 00 04 00 fd 87 00 00 14"),
        ],
    );
}

/// What the statement made on the way is released after the store.
#[test]
fn temporaries_are_released_after_the_store() {
    check(
        "Static x As String",
        &[
            (
                "x = w & \"a\"",
                "04 64 ff 3a 30 ff 00 00 fb ef 20 ff 60 5f 08 00 04 00 fd 87 00 00 35 20 ff 14",
            ),
            (
                "x = w + w",
                "04 64 ff 04 64 ff fb 94 30 ff 60 5f 08 00 04 00 fd 87 00 00 35 30 ff 14",
            ),
            (
                "x = Chr(1)",
                "f5 01 00 00 00 04 30 ff 0a 00 00 08 00 04 30 ff 60 5f 08 00 04 00 \
                 fd 87 00 00 35 30 ff 14",
            ),
        ],
    );
}

#[test]
fn a_held_string_is_copied() {
    check(
        "Static x As String",
        &[
            ("x = s", "6c 78 ff 5f 08 00 04 00 fd 91 00 00 14"),
            ("x = CStr(s)", "6c 78 ff 5f 08 00 04 00 fd 91 00 00 14"),
            ("x = \"a\"", "1b 00 00 5f 08 00 04 00 fd 91 00 00 14"),
            ("x = a(1)", "f5 01 00 00 00 04 44 ff 9e 5f 08 00 04 00 fd 91 00 00 14"),
        ],
    );
}

#[test]
fn the_store_names_the_variables_place_in_the_block() {
    check(
        "Static k As Long\nStatic x As String",
        &[
            ("x = CStr(n)", "6c 74 ff fb fe 5f 08 00 04 00 fd 87 04 00 14"),
            ("x = s", "6c 78 ff 5f 08 00 04 00 fd 91 04 00 14"),
        ],
    );
}
