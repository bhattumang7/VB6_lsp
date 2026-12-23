//! A numeric array element is stored before the strings made for the value or
//! an index are released.

mod common;

use common::{bytes, lower};

#[track_caller]
fn check(body: &str, expected: &str) {
    let source = format!(
        "Sub S0()\nDim b As Boolean\nDim n As Long\nDim s As String\nDim v As Variant\n\
         Dim a(3) As Boolean\nDim l(3) As Long\n{body}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    let code = lowered.result.as_ref().map(|module| module.procs[0].code.clone());
    assert_eq!(code.map_err(|error| *error), Ok(bytes(expected)), "{body}");
}

/// `s & s`, kept at -DC.
const JOIN: &str = "6c 70 ff 6c 70 ff 2a 23 24 ff";

#[test]
fn a_comparison_of_a_join_is_stored_and_then_the_join_is_released() {
    check(
        "a(1) = s & s = s",
        &format!("{JOIN} 6c 70 ff fb 30 f5 01 00 00 00 04 48 ff a2 2f 24 ff 14"),
    );
}

#[test]
fn the_length_of_a_join_is_stored_and_then_the_join_is_released() {
    check("l(1) = Len(s & s)", &format!("{JOIN} 4a f5 01 00 00 00 04 2c ff a3 2f 24 ff 14"));
}

#[test]
fn a_join_in_an_index_is_released_after_the_store() {
    check("l(Len(s & s)) = 1", &format!("f5 01 00 00 00 {JOIN} 4a 04 2c ff a3 2f 24 ff 14"));
}
