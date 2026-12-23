//! The strings `InStr` searches that are computed or converted are kept in
//! temporaries and released after the statement.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

/// The code of `S`, which has the `String`s `a`, `b` and `c` at -88, -8C and
/// -90, the `Long` `n` at -94 and the `Variant` `v`.
fn code(body: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "Sub G(ByVal x As Long)\nEnd Sub\nSub S()\nDim a As String\nDim b As String\n\
         Dim c As String\nDim n As Long\nDim v As Variant\n{body}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    match lowered.result.as_ref().err() {
        Some(error) => Err(*error),
        None => Ok(lowered.module().procs[1].code.clone()),
    }
}

#[track_caller]
fn check(body: &str, expected: &str) {
    assert_eq!(code(body), Ok(bytes(expected)), "{body}");
}

const ONE: &str = "f5 01 00 00 00";
const BINARY: &str = "f5 00 00 00 00 fe fd";

/// Where `n` is stored.
fn store() -> String {
    let code = code("n = InStr(a, b)").unwrap();
    code[code.len() - 4..code.len() - 1].iter().map(|b| format!("{b:02x} ")).collect()
}

#[test]
fn a_joined_string_is_kept_and_released() {
    let store = store();
    check(
        "n = InStr(a & b, c)",
        &format!("{ONE} 6c 78 ff 6c 74 ff 2a 23 58 ff 6c 70 ff {BINARY} {store} 2f 58 ff 14"),
    );
    check(
        "n = InStr(c, (a & b))",
        &format!("{ONE} 6c 70 ff 6c 78 ff 6c 74 ff 2a 23 58 ff {BINARY} {store} 2f 58 ff 14"),
    );
}

/// The second string has the earlier temporary and is released first.
#[test]
fn two_kept_strings_are_kept_from_the_second() {
    let store = store();
    check(
        "n = InStr(3, a & b, b & c)",
        &format!(
            "f5 03 00 00 00 6c 78 ff 6c 74 ff 2a 23 54 ff 6c 74 ff 6c 70 ff 2a 23 58 ff \
             {BINARY} {store} 32 04 00 58 ff 54 ff 14"
        ),
    );
}

#[test]
fn a_number_is_searched_as_a_new_string() {
    let store = store();
    check(
        "n = InStr(n, a)",
        &format!("{ONE} 6c 6c ff fb fe 23 58 ff 6c 78 ff {BINARY} {store} 2f 58 ff 14"),
    );
    check(
        "n = InStr(a, n)",
        &format!("{ONE} 6c 78 ff 6c 6c ff fb fe 23 58 ff {BINARY} {store} 2f 58 ff 14"),
    );
}

#[test]
fn a_condition_releases_before_the_branch() {
    check(
        "If InStr(a & b, c) = n Then\nEnd If",
        &format!(
            "{ONE} 6c 78 ff 6c 74 ff 2a 23 58 ff 6c 70 ff {BINARY} 6c 6c ff c7 2f 58 ff \
             1c 23 00 14"
        ),
    );
}

/// An argument of a call is kept until the call has been made.
#[test]
fn a_kept_string_of_an_argument_is_released_after_the_call() {
    check(
        "G InStr(a & b, c)",
        &format!("{ONE} 6c 78 ff 6c 74 ff 2a 23 58 ff 6c 70 ff {BINARY} 0a 00 00 04 00 2f 58 ff 14"),
    );
}

#[test]
fn a_start_made_from_a_new_string_is_refused() {
    let result = code("n = InStr(a & b, a, c)");
    assert!(result.is_err(), "{result:?}");
}

#[test]
fn a_variant_searched_is_refused() {
    assert!(code("n = InStr(v, a)").is_err());
    assert!(code("n = InStr(a, v)").is_err());
}
