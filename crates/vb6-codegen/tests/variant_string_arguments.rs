//! A `Variant` passed to a `String` parameter. For a `ByVal` parameter it is
//! converted straight into a temporary (`fd fe`), which the statement releases.
//! For a `ByRef` parameter the converted string is moved into the temporary
//! whose address is passed.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

const PROCEDURES: &str = "Dim m As Variant\n\
    Private Type R\n n As Long\n v As Variant\nEnd Type\n\
    Function F() As Variant\nEnd Function\n\
    Sub Ts(ByVal x As String)\nEnd Sub\nSub Rs(x As String)\nEnd Sub\n";

fn compile(statement: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "{PROCEDURES}Sub S(p As Variant, ByVal b As Variant)\nStatic z As Variant\n\
         Dim s As String, l As Long, v As Variant, q() As Variant, f(3) As Variant, r As R\n\
         {statement}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    match &lowered.result {
        Ok(_) => Ok(lowered.module().procs.last().expect("S").code.to_vec()),
        Err(error) => Err(*error),
    }
}

#[track_caller]
fn check(cases: &[(&str, &str)]) {
    for (statement, expected) in cases {
        assert_eq!(compile(statement), Ok(bytes(expected)), "{statement}");
    }
}

#[test]
fn a_variable_or_record_field_for_a_by_value_string() {
    check(&[
        ("Ts v", "04 64 ff fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Ts (v)", "04 64 ff fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Ts p", "6c 0c 00 fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Ts b", "04 10 00 fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Ts z", "5f 08 00 04 00 06 00 00 fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Ts (z)", "5f 08 00 04 00 06 00 00 fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Ts m", "07 08 00 00 00 fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Ts r.v", "04 34 ff fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
    ]);
}

#[test]
fn an_array_element_for_a_by_value_string() {
    check(&[
        ("Ts q(1)", "f5 01 00 00 00 6c 60 ff fc 96 fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Ts (q(1))", "f5 01 00 00 00 6c 60 ff fc 96 fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Ts f(1)", "f5 01 00 00 00 04 48 ff fc 96 fd fe 2c ff 0a 00 00 04 00 2f 2c ff 14"),
    ]);
}

/// The operator's own result stays in its `Variant` temporary, which is
/// released after the strings.
#[test]
fn a_computed_variant_for_a_by_value_string() {
    check(&[
        ("Ts v + 1", "04 64 ff 28 20 ff 01 00 fb 94 10 ff fd fe 0c ff 0a 00 00 04 00 2f 0c ff 35 10 ff 14"),
        (
            "Ts q(1) + 1",
            "f5 01 00 00 00 6c 60 ff 40 28 20 ff 01 00 fb 94 10 ff fd fe 0c ff 0a 00 00 04 00 \
             2f 0c ff 35 10 ff 14",
        ),
        ("Ts v & s", "04 64 ff 6c 78 ff 46 20 ff fb ef 10 ff fd fe 0c ff 0a 00 00 04 00 2f 0c ff 35 10 ff 14"),
        ("Ts Chr(1)", "f5 01 00 00 00 04 20 ff 0a 00 00 08 00 04 20 ff fd fe 1c ff 0a 01 00 04 00 2f 1c ff 35 20 ff 14"),
    ]);
}

#[test]
fn a_variant_for_the_string_of_a_runtime_function() {
    check(&[
        ("s = UCase$(v)", "04 64 ff fd fe 2c ff 0b 00 00 04 00 31 78 ff 2f 2c ff 14"),
        ("s = LCase$(v)", "04 64 ff fd fe 2c ff 0b 00 00 04 00 31 78 ff 2f 2c ff 14"),
        ("s = UCase$(z)", "5f 08 00 04 00 06 00 00 fd fe 2c ff 0b 00 00 04 00 31 78 ff 2f 2c ff 14"),
        ("s = UCase$(q(1))", "f5 01 00 00 00 6c 60 ff fc 96 fd fe 2c ff 0b 00 00 04 00 31 78 ff 2f 2c ff 14"),
        (
            "s = UCase$(v + 1)",
            "04 64 ff 28 20 ff 01 00 fb 94 10 ff fd fe 0c ff 0b 00 00 04 00 31 78 ff 2f 0c ff 35 10 ff 14",
        ),
        ("s = Left$(v, 2)", "f5 02 00 00 00 04 64 ff fd fe 2c ff 0b 00 00 08 00 31 78 ff 2f 2c ff 14"),
    ]);
}

#[test]
fn a_string_made_of_a_variant_for_a_by_reference_string() {
    check(&[
        ("Rs (v)", "04 64 ff fc 02 fd c7 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Rs (z)", "5f 08 00 04 00 06 00 00 fc 02 fd c7 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Rs (m)", "07 08 00 00 00 fc 02 fd c7 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Rs (r.v)", "04 34 ff fc 02 fd c7 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Rs (q(1))", "f5 01 00 00 00 6c 60 ff fc 96 fc 02 fd c7 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        ("Rs (f(1))", "f5 01 00 00 00 04 48 ff fc 96 fc 02 fd c7 2c ff 0a 00 00 04 00 2f 2c ff 14"),
        (
            "Rs v + 1",
            "04 64 ff 28 20 ff 01 00 fb 94 10 ff 60 fd c7 0c ff 0a 00 00 04 00 2f 0c ff 35 10 ff 14",
        ),
    ]);
}

/// A `Variant` variable, field or element named by itself does not match a
/// `ByRef` `String` parameter. Passing a `Variant` function result on is not
/// implemented.
#[test]
fn what_is_refused() {
    for statement in ["Rs v", "Rs m", "Rs p", "Rs z", "Rs r.v", "Rs q(1)", "Ts F()", "Rs F()"] {
        assert_eq!(compile(statement), Err(LowerErrorKind::UnsupportedNode), "{statement}");
    }
}
