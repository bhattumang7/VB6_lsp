//! Arguments of a standard module's procedures. A variable is passed as it is;
//! anything else is a value, which a `ByVal` parameter takes on the stack and a
//! `ByRef` parameter takes in a temporary. Strings made for a call are released
//! by the statement.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

const PROCEDURES: &str = "Const K = 5\nConst K2 = \"z\"\n\
    Sub Ts(ByVal x As String)\nEnd Sub\nSub Rs(x As String)\nEnd Sub\n\
    Sub Rl(x As Long)\nEnd Sub\nSub Ri(x As Integer)\nEnd Sub\nSub Rd(x As Double)\nEnd Sub\n\
    Sub Rf(x As Single)\nEnd Sub\nSub Rb(x As Byte)\nEnd Sub\nSub Rc(x As Currency)\nEnd Sub\n\
    Sub Vl(ByVal x As Long)\nEnd Sub\nSub Vv(ByVal x As Variant)\nEnd Sub\n\
    Sub Rv(x As Variant)\nEnd Sub\nSub Rq(x As Boolean)\nEnd Sub\n\
    Function H(x As Long) As String\nEnd Function\nFunction N(x As String) As Long\nEnd Function\n";

const DECLARATIONS: &str = "Dim s As String, t As String, l As Long, i As Integer, d As Double\n\
    Dim f As Single, b As Byte, c As Currency, v As Variant, q As Boolean\n";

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

/// `Foo(x)` as a statement brackets the argument; `Call Foo(x)` does not.
#[test]
fn a_bracketed_variable_is_passed_as_a_copy() {
    check(&[
        ("Rl (l)", "6c 70 ff 59 3c ff 0a 00 00 04 00 14"),
        ("Rl(l)", "6c 70 ff 59 3c ff 0a 00 00 04 00 14"),
        ("Call Rl(l)", "04 70 ff 0a 00 00 04 00 14"),
    ]);
}

/// A value of each type is stored by an instruction of its own, another one
/// while a floating value is still on the floating-point stack.
#[test]
fn a_number_computed_for_a_byref_parameter_is_stored_by_its_type() {
    check(&[
        ("Rl 1", "f5 01 00 00 00 59 3c ff 0a 00 00 04 00 14"),
        ("Rl K", "f5 05 00 00 00 59 3c ff 0a 00 00 04 00 14"),
        ("Rl l + 1", "6c 70 ff f5 01 00 00 00 aa 59 3c ff 0a 00 00 04 00 14"),
        ("Rl (i)", "6b 6e ff e7 59 3c ff 0a 00 00 04 00 14"),
        ("Ri i + i", "6b 6e ff 6b 6e ff a9 2b 40 ff 0a 00 00 04 00 14"),
        ("Ri (l)", "6c 70 ff e4 2b 40 ff 0a 00 00 04 00 14"),
        ("Rb b + 1", "fc e0 5e ff fc 14 f4 01 a9 fc 0d fd c2 40 ff 0a 00 00 04 00 14"),
        ("Rc c * 2", "6d 54 ff f4 02 b5 30 38 ff 0a 00 00 04 00 14"),
        ("Rd d * 2", "6f 64 ff f4 02 eb b3 fd c9 38 ff 0a 00 00 04 00 14"),
        ("Rd 1.5", "fa 00 00 00 00 00 00 f8 3f fd c9 38 ff 0a 00 00 04 00 14"),
        ("Rd (l)", "6c 70 ff ec fd c9 38 ff 0a 00 00 04 00 14"),
        ("Rf f + 1", "6e 60 ff f4 01 eb ab fd c8 3c ff 0a 00 00 04 00 14"),
        ("Rf 2", "f4 02 eb fd c8 3c ff 0a 00 00 04 00 14"),
        ("Rq l > 1", "6c 70 ff f5 01 00 00 00 db 2b 40 ff 0a 00 00 04 00 14"),
    ]);
}

#[test]
fn a_string_made_for_a_byval_parameter_is_kept_and_released() {
    check(&[
        ("Ts s & t", "6c 78 ff 6c 74 ff 2a 23 3c ff 0a 00 00 04 00 2f 3c ff 14"),
        ("Ts (s & t)", "6c 78 ff 6c 74 ff 2a 23 3c ff 0a 00 00 04 00 2f 3c ff 14"),
        ("Ts CStr(l)", "6c 70 ff fb fe 23 3c ff 0a 00 00 04 00 2f 3c ff 14"),
        ("Ts l", "6c 70 ff fb fe 23 3c ff 0a 00 00 04 00 2f 3c ff 14"),
    ]);
}

#[test]
fn a_string_held_elsewhere_is_pushed_for_a_byval_parameter() {
    check(&[
        ("Ts s", "6c 78 ff 0a 00 00 04 00 14"),
        ("Ts (s)", "6c 78 ff 0a 00 00 04 00 14"),
        ("Ts \"a\"", "1b 00 00 0a 01 00 04 00 14"),
        ("Ts K2", "1b 00 00 0a 01 00 04 00 14"),
    ]);
}

/// A string made for the call is moved into the temporary; one that a variable
/// or a constant holds is copied into it.
#[test]
fn a_byref_string_value_is_moved_or_copied_into_a_temporary() {
    check(&[
        ("Rs s", "04 78 ff 0a 00 00 04 00 14"),
        ("Rs s & t", "6c 78 ff 6c 74 ff 2a fd c7 3c ff 0a 00 00 04 00 2f 3c ff 14"),
        ("Rs CStr(l)", "6c 70 ff fb fe fd c7 3c ff 0a 00 00 04 00 2f 3c ff 14"),
        ("Rs Chr$(1)", "f5 01 00 00 00 0b 00 00 04 00 fd c7 3c ff 0a 01 00 04 00 2f 3c ff 14"),
        ("Rs H(l)", "04 70 ff 0b 00 00 04 00 fd c7 3c ff 0a 01 00 04 00 2f 3c ff 14"),
        ("Rs (s)", "6c 78 ff 43 3c ff 04 3c ff 0a 00 00 04 00 2f 3c ff 14"),
        ("Rs \"a\"", "1b 00 00 43 3c ff 04 3c ff 0a 01 00 04 00 2f 3c ff 14"),
        ("Rs K2", "1b 00 00 43 3c ff 04 3c ff 0a 01 00 04 00 2f 3c ff 14"),
        ("Rs s & t: Rs s", "6c 78 ff 6c 74 ff 2a fd c7 3c ff 0a 00 00 04 00 2f 3c ff 04 78 ff 0a 00 00 04 00 14"),
    ]);
}

#[test]
fn a_number_is_converted_from_a_made_string_or_variant() {
    check(&[
        ("Vl s & t", "6c 78 ff 6c 74 ff 2a 23 3c ff 50 0a 00 00 04 00 2f 3c ff 14"),
        ("Vl s & s", "6c 78 ff 6c 78 ff 2a 23 3c ff 50 0a 00 00 04 00 2f 3c ff 14"),
        ("Rl s & t", "6c 78 ff 6c 74 ff 2a 23 3c ff 50 59 38 ff 0a 00 00 04 00 2f 3c ff 14"),
        ("Vl v + 1", "04 44 ff 28 30 ff 01 00 fb 94 20 ff fc 22 0a 00 00 04 00 35 20 ff 14"),
        ("Rl v + 1", "04 44 ff 28 30 ff 01 00 fb 94 20 ff fc 22 59 1c ff 0a 00 00 04 00 35 20 ff 14"),
        ("Rl v & v", "04 44 ff 04 44 ff fb ef 30 ff fc 22 59 2c ff 0a 00 00 04 00 35 30 ff 14"),
    ]);
}

#[test]
fn the_variant_an_operator_computes_is_passed_byref_and_released() {
    check(&[
        ("Rv v + 1", "04 44 ff 28 30 ff 01 00 fb 94 20 ff 0a 00 00 04 00 35 20 ff 14"),
        ("Rv v & v", "04 44 ff 04 44 ff fb ef 30 ff 0a 00 00 04 00 35 30 ff 14"),
    ]);
}

#[test]
fn the_temporaries_of_nested_calls_are_released_after_the_statement() {
    check(&[
        ("s = H(l + 1)", "6c 70 ff f5 01 00 00 00 aa 59 3c ff 0b 00 00 04 00 31 78 ff 14"),
        ("Ts H(l + 1)", "6c 70 ff f5 01 00 00 00 aa 59 3c ff 0b 00 00 04 00 23 38 ff 0a 01 00 04 00 2f 38 ff 14"),
        ("Ts s & H(l)", "6c 78 ff 04 70 ff 0b 00 00 04 00 23 3c ff 2a 23 38 ff 0a 01 00 04 00 32 04 00 3c ff 38 ff 14"),
        ("l = N(s & t)", "6c 78 ff 6c 74 ff 2a fd c7 3c ff 5e 00 00 04 00 71 70 ff 2f 3c ff 14"),
        ("l = N((s))", "6c 78 ff 43 3c ff 04 3c ff 5e 00 00 04 00 71 70 ff 2f 3c ff 14"),
        ("l = N(s & t) + 1", "6c 78 ff 6c 74 ff 2a fd c7 3c ff 5e 00 00 04 00 f5 01 00 00 00 aa 71 70 ff 2f 3c ff 14"),
        ("l = N(Chr$(1)) + N(s)", "f5 01 00 00 00 0b 00 00 04 00 fd c7 3c ff 5e 01 00 04 00 04 78 ff 5e 01 00 04 00 aa 71 70 ff 2f 3c ff 14"),
        ("If N(CStr(l)) > 0 Then l = 1", "6c 70 ff fb fe fd c7 3c ff 5e 00 00 04 00 f5 00 00 00 00 db 2f 3c ff 1c 22 00 f5 01 00 00 00 71 70 ff 14"),
        ("Ts s & t: Ts s & t", "6c 78 ff 6c 74 ff 2a 23 3c ff 0a 00 00 04 00 2f 3c ff 6c 78 ff 6c 74 ff 2a 23 3c ff 0a 00 00 04 00 2f 3c ff 14"),
    ]);
}

/// A variable of another type cannot be passed `ByRef`. A fixed-length string
/// is not implemented.
#[test]
fn arguments_that_are_refused() {
    for statement in [
        "Rl v", "Rs l", "Dim w As String * 5: Rs w", "Dim w As String * 5: Ts w",
        "Dim w As String * 5: Rs (w)",
    ] {
        assert_eq!(compile(statement), Err(LowerErrorKind::UnsupportedNode), "{statement}");
    }
}

/// A runtime function written with `$` takes its `String` and number
/// parameters as a procedure's `ByVal` parameters do.
#[test]
fn values_made_for_a_runtime_function() {
    check(&[
        ("s = Trim$(s & t)", "6c 78 ff 6c 74 ff 2a 23 3c ff 0b 00 00 04 00 31 78 ff 2f 3c ff 14"),
        ("s = Trim$(l)", "6c 70 ff fb fe 23 3c ff 0b 00 00 04 00 31 78 ff 2f 3c ff 14"),
        ("s = Left$(s & t, 2)", "f5 02 00 00 00 6c 78 ff 6c 74 ff 2a 23 3c ff 0b 00 00 08 00 31 78 ff 2f 3c ff 14"),
        ("s = Chr$(l + 1)", "6c 70 ff f5 01 00 00 00 aa 0b 00 00 04 00 31 78 ff 14"),
        ("s = Mid$(s & t, 2)", "27 1c ff f5 02 00 00 00 6c 78 ff 6c 74 ff 2a 23 3c ff 0b 00 00 0c 00 31 78 ff 2f 3c ff 35 1c ff 14"),
        ("s = Trim$((s))", "6c 78 ff 0b 00 00 04 00 31 78 ff 14"),
        (
            "s = UCase$(l)",
            "6c 70 ff fb fe 23 3c ff 0b 00 00 04 00 31 78 ff 2f 3c ff 14",
        ),
        (
            "s = UCase$(s & t)",
            "6c 78 ff 6c 74 ff 2a 23 3c ff 0b 00 00 04 00 31 78 ff 2f 3c ff 14",
        ),
        (
            "s = Left$(Chr$(1), 1)",
            "f5 01 00 00 00 f5 01 00 00 00 0b 00 00 04 00 23 3c ff 0b 01 00 08 00 31 78 ff 2f 3c ff 14",
        ),
        ("s = Left$(s, Len(s & t))", "6c 78 ff 6c 74 ff 2a 23 3c ff 4a 6c 78 ff 0b 00 00 08 00 31 78 ff 2f 3c ff 14"),
    ]);
}

/// An object in brackets stands for the value of its default member, so it is
/// not passed as the object itself.
#[test]
fn a_bracketed_object_is_refused() {
    const OBJECTS: &str = "Sub Ov(ByVal x As Object)\nEnd Sub\nSub Or_(x As Object)\nEnd Sub\n\
        Function F(ByVal x As Object) As Long\nEnd Function\n";
    let compile = |statement: &str| {
        let source = format!(
            "{OBJECTS}Sub S(p As Object)\nDim o As Object, l As Long\n{statement}\nEnd Sub\n"
        );
        let lowered = lower(&source);
        match &lowered.result {
            Ok(_) => Ok(lowered.module().procs.last().expect("S").code.to_vec()),
            Err(error) => Err(*error),
        }
    };
    for statement in [
        "Ov (o)",
        "Ov(p)",
        "Call Ov((o))",
        "Ov ((o))",
        "Or_ (o)",
        "Call Or_((o))",
        "l = F((o))",
    ] {
        assert_eq!(compile(statement), Err(LowerErrorKind::UnsupportedNode), "{statement}");
    }
    assert_eq!(compile("Or_ o"), Ok(bytes("04 78 ff 0a 00 00 04 00 14")));
}

/// An object passed by value is held in a temporary of its own, which is not
/// implemented: no kind of source is pushed as it stands.
#[test]
fn an_object_passed_by_value_is_refused() {
    for statement in [
        // A local, a parameter and a module variable declared `As Object`.
        "Ov o",
        "Call Ov(o)",
        "Ov p",
        "Ov m",
        "l = F(o)",
        // Values that are not object variables.
        "Ov Nothing",
        "Ov v",
    ] {
        let source = format!(
            "Dim m As Object\nSub Ov(ByVal x As Object)\nEnd Sub\n\
             Function F(ByVal x As Object) As Long\nEnd Function\n\
             Sub S(p As Object)\nDim o As Object, l As Long, v As Variant\n{statement}\nEnd Sub\n"
        );
        assert_eq!(
            lower(&source).result.err(),
            Some(LowerErrorKind::UnsupportedNode),
            "{statement}"
        );
    }
}

/// The string made of a `Variant` variable is new: it is kept for a `ByVal`
/// parameter and moved into the temporary of a `ByRef` one.
#[test]
fn a_string_made_of_a_variant_variable() {
    check(&[
        ("Ts v", "04 44 ff fd fe 3c ff 0a 00 00 04 00 2f 3c ff 14"),
        ("Ts (v)", "04 44 ff fd fe 3c ff 0a 00 00 04 00 2f 3c ff 14"),
        ("Rs (v)", "04 44 ff fc 02 fd c7 3c ff 0a 00 00 04 00 2f 3c ff 14"),
        (
            "s = Trim$(v)",
            "04 44 ff fd fe 3c ff 0b 00 00 04 00 31 78 ff 2f 3c ff 14",
        ),
    ]);
}
