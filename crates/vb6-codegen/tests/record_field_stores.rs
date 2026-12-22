//! Stores into the fields of a local record. A `String` or `Variant` that is
//! not computed is copied into the field. A computed `String` is not moved into
//! a field: it is kept in a temporary, copied and released.

mod common;

use common::{bytes, lower};
use vb6_codegen::lower::LowerErrorKind;

fn source(body: &str) -> String {
    format!(
        "Type T\na As Integer\nd As String\nv As Variant\nl As Long\nEnd Type\n\
         Sub S()\nDim t As T, s As String, w As Variant, l As Long\n{body}\nEnd Sub\n\
         Function G() As String\nEnd Function\n"
    )
}

#[track_caller]
fn check(body: &str, expected: &str) {
    let lowered = lower(&source(body));
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(expected), "{body}");
}

#[test]
fn a_string_that_is_not_computed_is_copied() {
    check("t.d = s", "6c 5c ff 43 64 ff 14");
    check("t.d = \"a\"", "1b 00 00 43 64 ff 14");
    check("t.d = t.d", "6c 64 ff 43 64 ff 14");
}

#[test]
fn a_computed_string_is_copied_from_a_temporary() {
    check("t.d = G()", "0b 00 00 00 00 23 44 ff 43 64 ff 2f 44 ff 14");
    check("t.d = s & s", "6c 5c ff 6c 5c ff 2a 23 44 ff 43 64 ff 2f 44 ff 14");
    check("t.d = l", "6c 48 ff fb fe 23 44 ff 43 64 ff 2f 44 ff 14");
    check("t.d = CStr(l)", "6c 48 ff fb fe 23 44 ff 43 64 ff 2f 44 ff 14");
    check(
        "t.d = s & s & s",
        "6c 5c ff 6c 5c ff 2a 23 44 ff 6c 5c ff 2a 23 40 ff 43 64 ff 32 04 00 44 ff 40 ff 14",
    );
}

#[test]
fn a_variant_field_takes_what_a_variant_element_takes() {
    check("t.v = w", "04 4c ff fd 00 68 ff 14");
    check("t.v = s", "6c 5c ff 46 38 ff fd 00 68 ff 14");
    check("t.v = s & s", "6c 5c ff 6c 5c ff 2a 46 38 ff fc f6 68 ff 35 38 ff 14");
    check("t.v = 1", "28 38 ff 01 00 fc f6 68 ff 14");
}

#[test]
fn empty_and_null_into_a_variant_field_are_refused() {
    for body in ["t.v = Empty", "t.v = Null"] {
        assert_eq!(
            lower(&source(body)).result.err(),
            Some(LowerErrorKind::UnsupportedNode),
            "{body}"
        );
    }
}

/// `CStr` of a `String` makes a new one only for a plain variable.
#[test]
fn cstr_of_a_string_into_a_field_is_refused() {
    assert_eq!(
        lower(&source("t.d = CStr(s)")).result.err(),
        Some(LowerErrorKind::UnsupportedNode)
    );
}

/// The layout of such a record is not implemented.
#[test]
fn a_record_holding_a_fixed_string_or_an_array_is_refused() {
    for member in ["f As String * 4", "f(3) As Long"] {
        let source = format!(
            "Type T\n{member}\nn As Long\nEnd Type\nSub S()\nDim t As T\nt.n = 1\nEnd Sub\n"
        );
        assert_eq!(lower(&source).result.err(), Some(LowerErrorKind::UnsupportedType), "{member}");
    }
}
