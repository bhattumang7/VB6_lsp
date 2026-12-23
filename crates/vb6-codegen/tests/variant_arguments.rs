//! `Variant` parameters of a standard module's procedures. A `ByVal` parameter
//! takes the sixteen bytes of a `Variant`: a variable's as they stand, anything
//! else's once it has been made into a `Variant` in a temporary. A `ByRef`
//! parameter given a value takes the address of a temporary the statement
//! releases, since the procedure may store anything in it.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

const PROCEDURES: &str = "Const K = 5\nConst KS = \"z\"\nDim mv As Variant\n\
    Sub Vv(ByVal x As Variant)\nEnd Sub\nSub Two(ByVal x As Variant, ByVal y As Variant)\nEnd Sub\n\
    Function H() As Variant\nEnd Function\nSub Rv(x As Variant)\nEnd Sub\n\
    Function N() As Long\nEnd Function\n";

const DECLARATIONS: &str = "Dim s As String, t As String, l As Long, i As Integer, b As Byte\n\
    Dim c As Currency, d As Double, f As Single, dt As Date, q As Boolean\n\
    Dim v As Variant, w As Variant, a() As Variant, o As Object\nStatic sv As Variant\n";

fn compile(statement: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!("{PROCEDURES}Sub S()\n{DECLARATIONS}{statement}\nEnd Sub\n");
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
fn a_variant_variable_or_element_is_passed_as_it_is() {
    check(&[
        ("Vv v", "fc ed 3c ff 0a 00 00 10 00 14"),
        ("Call Vv(v)", "fc ed 3c ff 0a 00 00 10 00 14"),
        ("Vv mv", "fd dd 08 00 00 00 0a 00 00 10 00 14"),
        ("Vv sv", "5f 08 00 04 00 fd 7d 00 00 0a 00 00 10 00 14"),
        ("Vv a(1)", "f5 01 00 00 00 04 28 ff fc 9d 0a 00 00 10 00 14"),
    ]);
}

#[test]
fn a_variant_parameter_is_passed_on_by_its_value() {
    for (parameter, expected) in [
        ("x As Variant", "fd 1d 0c 00 0a 00 00 10 00 14"),
        ("ByVal x As Variant", "fc ed 0c 00 0a 00 00 10 00 14"),
    ] {
        let source = format!("Sub P({parameter})\nVv x\nEnd Sub\nSub Vv(ByVal x As Variant)\nEnd Sub\n");
        let lowered = lower(&source);
        assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(expected), "{parameter}");
    }
}

#[test]
fn a_constant_is_made_a_variant_in_a_temporary() {
    check(&[
        ("Vv 5", "28 14 ff 05 00 25 0a 00 00 10 00 14"),
        ("Vv (5)", "28 14 ff 05 00 25 0a 00 00 10 00 14"),
        ("Vv K", "28 14 ff 05 00 25 0a 00 00 10 00 14"),
        ("Vv 1", "28 14 ff 01 00 25 0a 00 00 10 00 14"),
        ("Vv 1.5", "fe c4 14 ff 00 00 00 00 00 00 f8 3f 25 0a 00 00 10 00 14"),
        ("Vv \"a\"", "3a 14 ff 00 00 25 0a 01 00 10 00 14"),
        ("Vv True", "63 14 ff 25 0a 00 00 10 00 14"),
        ("Vv Empty", "fc 67 14 ff 25 0a 00 00 10 00 14"),
        ("Vv Null", "fc 64 14 ff 25 0a 00 00 10 00 14"),
    ]);
}

/// A number's `Variant` holds nothing to release; a string variable's refers to
/// the variable.
#[test]
fn a_value_of_another_type_is_converted() {
    check(&[
        ("Vv l", "6c 70 ff fd 69 14 ff 25 0a 00 00 10 00 14"),
        ("Vv (l)", "6c 70 ff fd 69 14 ff 25 0a 00 00 10 00 14"),
        ("Vv i", "6b 6e ff 44 14 ff 25 0a 00 00 10 00 14"),
        ("Vv b", "fc e0 6c ff fd 67 14 ff 25 0a 00 00 10 00 14"),
        ("Vv c", "6d 64 ff 3f 14 ff 25 0a 00 00 10 00 14"),
        ("Vv d", "6f 5c ff fd 6b 14 ff 25 0a 00 00 10 00 14"),
        ("Vv f", "6e 58 ff fd 6a 14 ff 25 0a 00 00 10 00 14"),
        ("Vv dt", "6f 50 ff fd fb 14 ff 25 0a 00 00 10 00 14"),
        ("Vv q", "6b 4e ff fd f8 14 ff 25 0a 00 00 10 00 35 14 ff 14"),
        ("Vv s", "6c 78 ff 46 14 ff 25 0a 00 00 10 00 14"),
        ("Vv l + 1", "6c 70 ff f5 01 00 00 00 aa fd 69 14 ff 25 0a 00 00 10 00 14"),
        ("Vv -l", "6c 70 ff b8 fd 69 14 ff 25 0a 00 00 10 00 14"),
        ("Vv d * 2", "6f 5c ff f4 02 eb b3 fd 6b 14 ff 25 0a 00 00 10 00 14"),
    ]);
}

#[test]
fn a_computed_string_or_variant_is_released_after_the_call() {
    check(&[
        ("Vv s & t", "6c 78 ff 6c 74 ff 2a 46 14 ff 25 0a 00 00 10 00 35 14 ff 14"),
        ("Vv CStr(l)", "6c 70 ff fb fe 46 14 ff 25 0a 00 00 10 00 35 14 ff 14"),
        ("Vv v + w", "04 3c ff 04 2c ff fb 94 14 ff 25 0a 00 00 10 00 35 14 ff 14"),
        ("Vv v + 1", "04 3c ff 28 14 ff 01 00 fb 94 04 ff 25 0a 00 00 10 00 35 04 ff 14"),
        ("Vv v & w", "04 3c ff 04 2c ff fb ef 14 ff 25 0a 00 00 10 00 35 14 ff 14"),
        ("Vv v + q", "04 3c ff 6b 4e ff fd f8 14 ff fb 94 04 ff 25 0a 00 00 10 00 36 04 00 14 ff 04 ff 14"),
        ("Two s & s, v", "fc ed 3c ff 6c 78 ff 6c 78 ff 2a 46 14 ff 25 0a 00 00 20 00 35 14 ff 14"),
    ]);
}

#[test]
fn forms_that_are_not_implemented_are_refused() {
    for statement in ["Vv(v)", "Vv (v)", "Vv H()", "Vv o", "Vv -v"] {
        assert!(compile(statement).is_err(), "{statement}");
    }
}

#[test]
fn a_number_given_by_reference_is_made_in_a_released_temporary() {
    check(&[
        ("Rv 1", "28 04 ff 01 00 0a 00 00 04 00 35 04 ff 14"),
        ("Rv K", "28 04 ff 05 00 0a 00 00 04 00 35 04 ff 14"),
        ("Rv 1.5", "fe c4 04 ff 00 00 00 00 00 00 f8 3f 0a 00 00 04 00 35 04 ff 14"),
        ("Rv True", "63 04 ff 0a 00 00 04 00 35 04 ff 14"),
        ("Rv (l)", "6c 70 ff fd 69 04 ff 0a 00 00 04 00 35 04 ff 14"),
        ("Rv l + 1", "6c 70 ff f5 01 00 00 00 aa fd 69 04 ff 0a 00 00 04 00 35 04 ff 14"),
        ("Rv N()", "5e 00 00 00 00 fd 69 04 ff 0a 01 00 04 00 35 04 ff 14"),
        ("Rv (q)", "6b 4e ff fd f8 14 ff 0a 00 00 04 00 35 14 ff 14"),
        ("Rv l > 1", "6c 70 ff f5 01 00 00 00 db fd f8 14 ff 0a 00 00 04 00 35 14 ff 14"),
        ("Rv 1: Rv 2", "28 04 ff 01 00 0a 00 00 04 00 35 04 ff 28 04 ff 02 00 0a 00 00 04 00 35 04 ff 14"),
    ]);
}

/// A string that a constant or a variable holds is made a `Variant` and that is
/// copied; a computed string's `Variant` owns it and is passed as it is.
#[test]
fn a_string_given_by_reference() {
    check(&[
        ("Rv \"a\"", "3a 14 ff 00 00 4e 04 ff 04 04 ff 0a 01 00 04 00 35 04 ff 14"),
        ("Rv KS", "3a 14 ff 00 00 4e 04 ff 04 04 ff 0a 01 00 04 00 35 04 ff 14"),
        ("Rv (s)", "6c 78 ff 46 14 ff 4e 04 ff 04 04 ff 0a 00 00 04 00 35 04 ff 14"),
        ("Rv s & t", "6c 78 ff 6c 74 ff 2a 46 14 ff 0a 00 00 04 00 35 14 ff 14"),
        ("Rv CStr(l)", "6c 70 ff fb fe 46 14 ff 0a 00 00 04 00 35 14 ff 14"),
    ]);
}

#[test]
fn values_for_a_byref_variant_that_are_not_implemented_are_refused() {
    for statement in ["Rv l", "Rv s", "Rv q", "Rv Empty", "Rv Null", "Rv (v)", "Rv (a(1))", "Rv o", "Rv (o)"] {
        assert!(compile(statement).is_err(), "{statement}");
    }
}
