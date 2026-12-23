//! Runtime-library string functions. Written with `$` they return a `String`
//! and take `String` parameters; written without it they return a `Variant`
//! and take `Variant` parameters.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

const DECLARATIONS: &str = "Dim a() As String, s As String, t As String, l As Long\n\
                            Dim v As Variant, q() As Variant, r As Boolean\n";

fn compile(statement: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!("Sub S()\n{DECLARATIONS}{statement}\nEnd Sub\n");
    let lowered = lower(&source);
    match &lowered.result {
        Ok(_) => Ok(lowered.module().procs[0].code.to_vec()),
        Err(error) => Err(*error),
    }
}

#[track_caller]
fn check(statement: &str, expected: &str) {
    assert_eq!(compile(statement), Ok(bytes(expected)), "{statement}");
}

#[test]
fn a_dollar_function_leaves_its_string_which_is_moved_into_a_variable() {
    for (statement, expected) in [
        ("s = Chr$(1)", "f5 01 00 00 00 0b 00 00 04 00 31 74 ff 14"),
        ("s = Chr$(l)", "6c 6c ff 0b 00 00 04 00 31 74 ff 14"),
        ("s = Trim$(t)", "6c 70 ff 0b 00 00 04 00 31 74 ff 14"),
        ("s = Left$(t, l)", "6c 6c ff 6c 70 ff 0b 00 00 08 00 31 74 ff 14"),
        ("s = Left$(\"x\", 2)", "f5 02 00 00 00 1b 00 00 0b 01 00 08 00 31 74 ff 14"),
    ] {
        check(statement, expected);
    }
}

/// `Hex$` and the second argument of `String$` are declared `Variant`, and the
/// omitted length of `Mid$` is passed as a Missing variant which is released.
#[test]
fn the_variant_parameters_of_a_dollar_function() {
    for (statement, expected) in [
        ("s = Hex$(l)", "04 6c ff 4d 44 ff 03 40 0b 00 00 04 00 31 74 ff 14"),
        (
            "s = String$(3, t)",
            "04 70 ff 4d 44 ff 08 40 f5 03 00 00 00 0b 00 00 08 00 31 74 ff 14",
        ),
        (
            "s = Mid$(t, 2)",
            "27 34 ff f5 02 00 00 00 6c 70 ff 0b 00 00 0c 00 31 74 ff 35 34 ff 14",
        ),
    ] {
        check(statement, expected);
    }
}

#[test]
fn a_dollar_result_is_kept_in_a_string_temporary_by_what_uses_it() {
    for (statement, expected) in [
        ("s = t & Chr$(1)", "6c 70 ff f5 01 00 00 00 0b 00 00 04 00 23 50 ff 2a 31 74 ff 2f 50 ff 14"),
        ("s = Chr$(1) & t", "f5 01 00 00 00 0b 00 00 04 00 23 50 ff 6c 70 ff 2a 31 74 ff 2f 50 ff 14"),
        ("s = Space$(2) + t", "f5 02 00 00 00 0b 00 00 04 00 23 50 ff 6c 70 ff 2a 31 74 ff 2f 50 ff 14"),
        ("l = Len(Chr$(1))", "f5 01 00 00 00 0b 00 00 04 00 23 50 ff 4a 71 6c ff 2f 50 ff 14"),
        ("r = s = Chr$(1)", "6c 74 ff f5 01 00 00 00 0b 00 00 04 00 23 50 ff fb 30 70 56 ff 2f 50 ff 14"),
        ("a(1) = Trim$(s)", "6c 74 ff 0b 00 00 04 00 23 50 ff f5 01 00 00 00 04 78 ff 3b 2f 50 ff 14"),
    ] {
        check(statement, expected);
    }
}

#[test]
fn a_plain_function_returns_a_variant_in_a_temporary() {
    for (statement, expected) in [
        (
            "s = Chr(1)",
            "f5 01 00 00 00 04 44 ff 0a 00 00 08 00 04 44 ff 60 31 74 ff 35 44 ff 14",
        ),
        (
            "v = Trim(s)",
            "04 74 ff 4d 44 ff 08 40 04 34 ff 0a 00 00 08 00 04 34 ff fc f6 5c ff 14",
        ),
    ] {
        check(statement, expected);
    }
}

/// A join with a plain function's result is a `Variant` join.
#[test]
fn a_join_with_a_plain_result_joins_variants() {
    check(
        "s = t & Chr(1)",
        "6c 70 ff 46 34 ff f5 01 00 00 00 04 44 ff 0a 00 00 08 00 04 44 ff fb ef 24 ff \
         60 31 74 ff 36 04 00 44 ff 24 ff 14",
    );
}

#[test]
fn what_is_not_implemented_with_a_runtime_result_is_refused() {
    for statement in [
        "l = Chr$(1)",
        "v = Chr$(1)",
        "q(1) = Trim$(s)",
        "s = UCase$(v)",
        "s = UCase$(l)",
        "s = UCase$(s & t)",
        "s = Left$(Chr$(1), 1)",
        "l = Asc(Chr$(1))",
        "s = Mid$(t, 2) & s",
    ] {
        assert_eq!(compile(statement), Err(LowerErrorKind::UnsupportedNode), "{statement}");
    }
}

/// A `Declare`d function is called differently from a procedure or a runtime
/// function, and calling one is not implemented wherever its `String` is used.
#[test]
fn the_string_of_a_declared_function_is_refused() {
    for statement in ["s = F()", "s = t & F()", "l = Len(F())", "s = Left$(F(), 1)", "F"] {
        let source = format!(
            "Declare Function F Lib \"x\" () As String\n\
             Sub S()\nDim s As String, t As String, l As Long\n{statement}\nEnd Sub\n"
        );
        let kind = lower(&source).result.as_ref().map(|_| ()).map_err(|error| *error);
        assert_eq!(kind, Err(LowerErrorKind::UnsupportedNode), "{statement}");
    }
}
