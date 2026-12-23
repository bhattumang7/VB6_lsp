//! Calls that leave out `Optional` arguments. A parameter with a default takes
//! it as if the call had written it. One without takes zero of its own type, an
//! empty string reference, or, for a `Variant`, the value that says the
//! argument is missing.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

/// One `Sub` named for the parameter's passing and type, for each type.
fn procedures() -> String {
    let types = [
        ("Byte", "Byte"),
        ("Bool", "Boolean"),
        ("Int", "Integer"),
        ("Lng", "Long"),
        ("Sng", "Single"),
        ("Dbl", "Double"),
        ("Dat", "Date"),
        ("Cur", "Currency"),
        ("Str", "String"),
        ("Var", "Variant"),
        ("Obj", "Object"),
    ];
    types
        .iter()
        .map(|(name, ty)| {
            format!(
                "Sub V{name}(Optional ByVal a As {ty})\nEnd Sub\n\
                 Sub R{name}(Optional a As {ty})\nEnd Sub\n"
            )
        })
        .collect()
}

const DECLARATIONS: &str = "Dim l As Long, i As Integer, s As String, v As Variant, d As Double, o As Object";

/// The code of `S`, the last procedure, whose body is `statement`.
fn compile_with(procedures: &str, statement: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!("{procedures}Sub S()\n{DECLARATIONS}\n{statement}\nEnd Sub\n");
    let lowered = lower(&source);
    match &lowered.result {
        Ok(_) => Ok(lowered.module().procs.last().expect("S").code.to_vec()),
        Err(error) => Err(*error),
    }
}

#[track_caller]
fn check(procedures: &str, cases: &[(&str, &str)]) {
    for (statement, expected) in cases {
        assert_eq!(compile_with(procedures, statement), Ok(bytes(expected)), "{statement}");
    }
}

#[test]
fn a_by_value_parameter_without_a_default_takes_zero_of_its_type() {
    check(
        &procedures(),
        &[
            ("VByte", "f4 00 0a 00 00 04 00 14"),
            ("VBool", "f4 00 0a 00 00 04 00 14"),
            ("VInt", "f4 00 0a 00 00 04 00 14"),
            ("VLng", "f5 00 00 00 00 0a 00 00 04 00 14"),
            ("VSng", "f5 00 00 00 00 0a 00 00 04 00 14"),
            ("VDbl", "f6 00 00 00 00 00 00 00 00 0a 00 00 08 00 14"),
            ("VDat", "f6 00 00 00 00 00 00 00 00 0a 00 00 08 00 14"),
            ("VCur", "f6 00 00 00 00 00 00 00 00 0a 00 00 08 00 14"),
            ("VStr", "f5 00 00 00 00 0a 00 00 04 00 14"),
            ("VVar", "27 44 ff 25 0a 00 00 10 00 14"),
        ],
    );
}

#[test]
fn a_by_reference_parameter_without_a_default_takes_a_temporary() {
    check(
        &procedures(),
        &[
            ("RByte", "f4 00 fd c2 52 ff 0a 00 00 04 00 14"),
            ("RBool", "f4 00 2b 52 ff 0a 00 00 04 00 14"),
            ("RInt", "f4 00 2b 52 ff 0a 00 00 04 00 14"),
            ("RLng", "f5 00 00 00 00 59 50 ff 0a 00 00 04 00 14"),
            ("RSng", "f9 00 00 00 00 fd c8 50 ff 0a 00 00 04 00 14"),
            ("RDbl", "fa 00 00 00 00 00 00 00 00 fd c9 4c ff 0a 00 00 04 00 14"),
            ("RDat", "fa 00 00 00 00 00 00 00 00 fd c9 4c ff 0a 00 00 04 00 14"),
            ("RCur", "f6 00 00 00 00 00 00 00 00 30 4c ff 0a 00 00 04 00 14"),
            ("RStr", "f5 00 00 00 00 43 50 ff 04 50 ff 0a 00 00 04 00 2f 50 ff 14"),
            ("RVar", "27 34 ff 0a 00 00 04 00 35 34 ff 14"),
        ],
    );
}

#[test]
fn an_argument_left_out_between_commas_is_left_out() {
    let procedures = "Sub Two(a As Long, Optional b, Optional ByVal c As Long)\nEnd Sub\n";
    check(
        procedures,
        &[
            ("Two 1, , 2", "f5 02 00 00 00 27 30 ff f5 01 00 00 00 59 50 ff 0a 00 00 0c 00 35 30 ff 14"),
            ("Two 1", "f5 00 00 00 00 27 30 ff f5 01 00 00 00 59 50 ff 0a 00 00 0c 00 35 30 ff 14"),
        ],
    );
}

#[test]
fn a_function_is_called_with_or_without_brackets() {
    let procedures = "Function F(Optional a As Long) As Long\nEnd Function\n";
    let expected = "f5 00 00 00 00 59 50 ff 5e 00 00 04 00 71 78 ff 14";
    check(procedures, &[("l = F()", expected), ("l = F", expected)]);
}

/// Each parameter with its default, and the call that writes the default out.
#[test]
fn a_default_is_passed_as_if_the_call_had_written_it() {
    let cases = [
        ("ByVal a As Integer = 5", "5"),
        ("ByVal a As Long = 5", "5"),
        ("ByVal a As Long = -5", "-5"),
        ("ByVal a As Long = 100000", "100000"),
        ("ByVal a As Long = K", "K"),
        ("ByVal a As Double = 1.5", "1.5"),
        ("ByVal a As Boolean = True", "True"),
        ("ByVal a As String = \"x\"", "\"x\""),
        ("ByVal a As Variant = 5", "5"),
        ("ByVal a As Variant = -1", "-1"),
        ("ByVal a As Variant = \"x\"", "\"x\""),
        ("ByVal a As Variant = Empty", "Empty"),
        ("a As Integer = 5", "5"),
        ("a As Long = 5", "5"),
        ("a As Double = 1.5", "1.5"),
        ("a As String = \"x\"", "\"x\""),
        ("a As Variant = 5", "5"),
        ("a As Variant = \"x\"", "\"x\""),
    ];
    for (parameter, argument) in cases {
        let procedures = format!("Const K = 7\nSub P(Optional {parameter})\nEnd Sub\n");
        let omitted = compile_with(&procedures, "P");
        assert!(omitted.is_ok(), "{parameter}: {omitted:?}");
        assert_eq!(omitted, compile_with(&procedures, &format!("P {argument}")), "{parameter}");
    }
}

#[test]
fn a_default_is_the_one_its_own_parameter_declares() {
    let procedures = "Sub P(Optional ByVal a As Long = 5, Optional ByVal b As Long = 6)\nEnd Sub\n";
    check(
        procedures,
        &[
            ("P", "f5 06 00 00 00 f5 05 00 00 00 0a 00 00 08 00 14"),
            ("P 7", "f5 06 00 00 00 f5 07 00 00 00 0a 00 00 08 00 14"),
            ("P , 7", "f5 07 00 00 00 f5 05 00 00 00 0a 00 00 08 00 14"),
        ],
    );
}

/// A numeric default of another type is passed as a value of the parameter's
/// type, the way the zero of that type is passed.
#[test]
fn a_default_of_another_numeric_type_is_passed_as_the_parameter_type() {
    const BY_VAL_END: &str = "0a 00 00 04 00 14";
    const BY_VAL_END_8: &str = "0a 00 00 08 00 14";
    let five = "00 00 00 00 00 00 14 40";
    for (parameter, expected) in [
        ("ByVal a As Byte = 5", format!("f4 05 {BY_VAL_END}")),
        ("a As Byte = 5", format!("f4 05 fd c2 52 ff {BY_VAL_END}")),
        ("ByVal a As Integer = 7&", format!("f4 07 {BY_VAL_END}")),
        ("a As Integer = 7&", format!("f4 07 2b 52 ff {BY_VAL_END}")),
        ("ByVal a As Long = 2#", format!("f5 02 00 00 00 {BY_VAL_END}")),
        ("ByVal a As Single = 1.5", format!("f5 00 00 c0 3f {BY_VAL_END}")),
        ("a As Single = 1.5", format!("f9 00 00 c0 3f fd c8 50 ff {BY_VAL_END}")),
        ("ByVal a As Single = -3", format!("f5 00 00 40 c0 {BY_VAL_END}")),
        ("ByVal a As Double = 5", format!("f6 {five} {BY_VAL_END_8}")),
        ("a As Double = 5", format!("fa {five} fd c9 4c ff {BY_VAL_END}")),
        ("ByVal a As Double = -5", format!("f6 00 00 00 00 00 00 14 c0 {BY_VAL_END_8}")),
        ("ByVal a As Double = 1.25@", format!("f6 00 00 00 00 00 00 f4 3f {BY_VAL_END_8}")),
        ("ByVal a As Date = 5", format!("f6 {five} {BY_VAL_END_8}")),
        ("a As Date = 5", format!("fa {five} fd c9 4c ff {BY_VAL_END}")),
        ("ByVal a As Currency = 5", format!("f6 50 c3 00 00 00 00 00 00 {BY_VAL_END_8}")),
        ("a As Currency = -5", format!("f6 b0 3c ff ff ff ff ff ff 30 4c ff {BY_VAL_END}")),
    ] {
        let procedures = format!("Sub P(Optional {parameter})\nEnd Sub\n");
        check(&procedures, &[("P", &expected)]);
    }
}

#[test]
fn a_number_given_as_a_boolean_default_is_true_unless_zero() {
    for (default, written) in [("1", "True"), ("-2.5", "True"), ("0&", "False")] {
        let procedures = format!("Sub P(Optional ByVal a As Boolean = {default})\nEnd Sub\n");
        let omitted = compile_with(&procedures, "P");
        assert!(omitted.is_ok(), "{default}: {omitted:?}");
        assert_eq!(omitted, compile_with(&procedures, &format!("P {written}")), "{default}");
    }
}

#[test]
fn a_named_argument_goes_to_the_parameter_of_its_name() {
    let procedures = "Sub P(ByVal a As Long, Optional ByVal b As Long, Optional ByVal c As Long = 3)\nEnd Sub\n";
    check(
        procedures,
        &[
            ("P b:=2, a:=1", "f5 03 00 00 00 f5 02 00 00 00 f5 01 00 00 00 0a 00 00 0c 00 14"),
            ("P C:=9, A:=1", "f5 09 00 00 00 f5 00 00 00 00 f5 01 00 00 00 0a 00 00 0c 00 14"),
            ("P 1, c:=9", "f5 09 00 00 00 f5 00 00 00 00 f5 01 00 00 00 0a 00 00 0c 00 14"),
            ("Call P(1, b:=2)", "f5 03 00 00 00 f5 02 00 00 00 f5 01 00 00 00 0a 00 00 0c 00 14"),
        ],
    );
}

/// Whether an argument is passed by value or by reference is decided by the
/// parameter it names, not by where it is written.
#[test]
fn a_named_argument_is_passed_as_the_parameter_it_names_is_declared() {
    let procedures = "Sub P(Optional ByVal a As Long, Optional b As Long)\nEnd Sub\n";
    check(
        procedures,
        &[
            ("P b:=2, a:=1", "f5 02 00 00 00 59 50 ff f5 01 00 00 00 0a 00 00 08 00 14"),
            ("P a:=1", "f5 00 00 00 00 59 50 ff f5 01 00 00 00 0a 00 00 08 00 14"),
            ("P b:=2", "f5 02 00 00 00 59 50 ff f5 00 00 00 00 0a 00 00 08 00 14"),
        ],
    );
}

/// Temporaries are placed in the order the arguments are written, then for
/// those left out; the pushes stay in the order of the parameters.
#[test]
fn temporaries_of_named_arguments_are_placed_in_the_order_written() {
    let procedures = "Sub P(Optional a As Long, Optional b As Long, Optional c As Long)\nEnd Sub\n";
    check(
        procedures,
        &[
            (
                "P 1, 2, 3",
                "f5 03 00 00 00 59 48 ff f5 02 00 00 00 59 4c ff f5 01 00 00 00 59 50 ff \
                 0a 00 00 0c 00 14",
            ),
            (
                "P c:=3, b:=2, a:=1",
                "f5 03 00 00 00 59 50 ff f5 02 00 00 00 59 4c ff f5 01 00 00 00 59 48 ff \
                 0a 00 00 0c 00 14",
            ),
            (
                "P 1, c:=3",
                "f5 03 00 00 00 59 4c ff f5 00 00 00 00 59 48 ff f5 01 00 00 00 59 50 ff \
                 0a 00 00 0c 00 14",
            ),
            (
                "P , c:=3",
                "f5 03 00 00 00 59 4c ff f5 00 00 00 00 59 48 ff f5 00 00 00 00 59 50 ff \
                 0a 00 00 0c 00 14",
            ),
            (
                "P b:=2",
                "f5 00 00 00 00 59 48 ff f5 02 00 00 00 59 50 ff f5 00 00 00 00 59 4c ff \
                 0a 00 00 0c 00 14",
            ),
        ],
    );
}

#[test]
fn a_function_takes_named_arguments() {
    let procedures = "Function F(Optional ByVal a As Long, Optional ByVal b As Long) As Long\nEnd Function\n";
    let expected = "f5 02 00 00 00 f5 01 00 00 00 5e 00 00 08 00 71 78 ff 14";
    check(procedures, &[("l = F(b:=2, a:=1)", expected)]);
}

#[test]
fn what_is_not_implemented_is_refused() {
    for (parameter, statement, error) in [
        // The sign of a floating-point zero that was negated is left open.
        ("a As Single = -0#", "P", LowerErrorKind::UnsupportedType),
        ("a As Object", "P", LowerErrorKind::UnsupportedType),
        // A parameter given both by position and by name.
        ("a As Long, Optional b As Long", "P 1, a:=2", LowerErrorKind::UnsupportedNode),
        ("a As Long, Optional b As Long", "P b:=1, b:=2", LowerErrorKind::UnsupportedNode),
        // A name no parameter has, and an argument too many.
        ("a As Long", "P z:=1", LowerErrorKind::UnsupportedNode),
        ("a As Long", "P 1, 2", LowerErrorKind::UnsupportedNode),
    ] {
        let procedures = format!("Sub P(Optional {parameter})\nEnd Sub\n");
        assert_eq!(compile_with(&procedures, statement), Err(error), "{parameter}: {statement}");
    }
    // A named call that gives a required parameter no argument.
    let procedures = "Sub P(a As Long, Optional b As Long)\nEnd Sub\n";
    assert_eq!(compile_with(procedures, "P b:=1"), Err(LowerErrorKind::UnsupportedNode));
}

/// A default is converted to the parameter's type where it is declared: a
/// number is rounded, halves to even, and `True` is 255 as a `Byte`.
#[test]
fn a_default_is_the_value_converted_to_the_parameter_type() {
    const END: &str = "0a 00 00 04 00 14";
    for (parameter, expected) in [
        ("a As Single = 0.1", format!("f9 cd cc cc 3d fd c8 50 ff {END}")),
        ("a As Single = 16777217", format!("f9 00 00 80 4b fd c8 50 ff {END}")),
        ("ByVal a As Integer = 1.5", format!("f4 02 {END}")),
        ("ByVal a As Integer = 2.5", format!("f4 02 {END}")),
        ("ByVal a As Byte = True", format!("f3 ff 00 {END}")),
        // A negative `Integer` keeps the two-byte literal.
        ("ByVal a As Integer = -1", format!("f3 ff ff {END}")),
        ("ByVal a As Integer = -5", format!("f3 fb ff {END}")),
        ("ByVal a As Integer = -200", format!("f3 38 ff {END}")),
        ("ByVal a As Boolean = True", format!("f4 ff {END}")),
        ("a As Integer = -5", "f3 fb ff 2b 52 ff 0a 00 00 04 00 14".to_string()),
        ("ByVal a As Long = 1 + 2", format!("f5 03 00 00 00 {END}")),
    ] {
        let procedures = format!("Sub P(Optional {parameter})\nEnd Sub\n");
        check(&procedures, &[("P", &expected)]);
    }
    let procedures = "Const K = 7\nSub P(Optional ByVal a As Double = K)\nEnd Sub\n";
    check(procedures, &[("P", "f6 00 00 00 00 00 00 1c 40 0a 00 00 08 00 14")]);
}

/// The value of a `Variant`'s default that is an operation is not passed by
/// compiling the operation.
#[test]
fn an_operation_as_the_default_of_a_variant_is_refused() {
    let procedures = "Sub P(Optional a As Variant = 1 + 2)\nEnd Sub\n";
    assert_eq!(compile_with(procedures, "P"), Err(LowerErrorKind::UnsupportedNode));
}
