//! `CVar`, and `Len`, `Abs`, `Int`, `Fix` and `InStr` of `Variant`s.
//!
//! `CVar` of a constant, variable or number makes the `Variant` an assignment
//! or operator would make of it. The functions of a `Variant` have a `Variant`
//! result in a temporary. `Len`, `Abs`, `Int` and `Fix` own nothing, so only
//! what their operand made is released; the result of `InStr` is listed for
//! release wherever it is not moved on.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

/// The code of `S`, which has the `Variant`s `v` and `w`, the `String` `s`,
/// the `Long` `n` and the `Variant` array `a`.
fn code(body: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "Function F() As Variant\nEnd Function\nSub G(ByVal x As Variant)\nEnd Sub\n\
         Sub S()\nDim v As Variant\nDim w As Variant\nDim s As String\nDim n As Long\n\
         Dim a(2) As Variant\n{body}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    match lowered.result.as_ref().err() {
        Some(error) => Err(*error),
        None => Ok(lowered.module().procs[2].code.clone()),
    }
}

#[track_caller]
fn check(body: &str, expected: &str) {
    assert_eq!(code(body), Ok(bytes(expected)), "{body}");
}

#[test]
fn cvar_is_the_conversion_an_assignment_makes() {
    for (converted, plain) in [
        ("v = CVar(n)", "v = n"),
        ("v = CVar(s)", "v = s"),
        ("v = CVar(w)", "v = w"),
        ("v = CVar(CVar(n))", "v = n"),
        ("G CVar(n)", "G n"),
    ] {
        assert_eq!(code(converted), code(plain), "{converted}");
    }
    check("v = CVar(n)", "6c 54 ff fd 69 28 ff fc f6 6c ff 14");
    check("v = CVar(s)", "6c 58 ff 46 28 ff fd 00 6c ff 14");
    check("v = CVar(w)", "04 5c ff fd 00 6c ff 14");
    check("v = CVar(1)", "28 28 ff 01 00 fc f6 6c ff 14");
}

#[test]
fn cvar_is_an_operand_of_variant_operators() {
    check("v = CVar(n) + w", "6c 54 ff fd 69 28 ff 04 5c ff fb 94 18 ff fc f6 6c ff 14");
    check("v = w + CVar(1)", "04 5c ff 28 28 ff 01 00 fb 94 18 ff fc f6 6c ff 14");
    check("If CVar(n) = w Then\nEnd If", "6c 54 ff fd 69 28 ff 04 5c ff fb 33 1c 0f 00 14");
    check("If CVar(n) Then\nEnd If", "6c 54 ff fd 69 28 ff ff 1b 1c 0c 00 14");
}

#[test]
fn a_function_of_a_variant_variable() {
    check("v = Len(w)", "04 5c ff fb eb 28 ff fc f6 6c ff 14");
    check("v = Abs(w)", "04 5c ff fb d9 28 ff fc f6 6c ff 14");
    check("v = Int(w)", "04 5c ff fb e9 28 ff fc f6 6c ff 14");
    check("v = Fix(w)", "04 5c ff fb e1 28 ff fc f6 6c ff 14");
    check("n = Len(w)", "04 5c ff fb eb 28 ff fc 22 71 54 ff 14");
    check("s = Len(w)", "04 5c ff fb eb 28 ff 60 31 58 ff 14");
    check("v = Len(a(1))", "f5 01 00 00 00 04 3c ff 40 fb eb 28 ff fc f6 6c ff 14");
    check("v = Len(CVar(n))", "6c 54 ff fd 69 28 ff fb eb 18 ff fc f6 6c ff 14");
    check("G Len(w)", "04 5c ff fb eb 28 ff 25 0a 00 00 10 00 14");
    check("If Len(w) Then\nEnd If", "04 5c ff fb eb 28 ff ff 1b 1c 0c 00 14");
}

#[test]
fn what_the_operand_of_a_function_made_is_released() {
    check(
        "v = Len(w & v)",
        "04 5c ff 04 6c ff fb ef 28 ff fb eb 18 ff fc f6 6c ff 35 28 ff 14",
    );
    check("v = Len(F())", "04 28 ff 0a 00 00 04 00 04 28 ff fb eb 18 ff fc f6 6c ff 35 28 ff 14");
    check(
        "v = Abs(w + v)",
        "04 5c ff 04 6c ff fb 94 28 ff fb d9 18 ff fc f6 6c ff 35 28 ff 14",
    );
}

const COMPARE: &str = "f5 00 00 00 00 fe fe";

#[test]
fn instr_of_variants() {
    check(
        "v = InStr(w, s)",
        &format!("f5 01 00 00 00 04 5c ff 6c 58 ff 46 28 ff {COMPARE} 18 ff fc f6 6c ff 14"),
    );
    check(
        "v = InStr(s, w)",
        &format!("f5 01 00 00 00 6c 58 ff 46 28 ff 04 5c ff {COMPARE} 18 ff fc f6 6c ff 14"),
    );
    check(
        "v = InStr(w, \"a\")",
        &format!("f5 01 00 00 00 04 5c ff 3a 28 ff 00 00 {COMPARE} 18 ff fc f6 6c ff 14"),
    );
    check(
        "v = InStr(n, w, v)",
        &format!("6c 54 ff 04 5c ff 04 6c ff {COMPARE} 28 ff fc f6 6c ff 14"),
    );
    check(
        "v = InStr(w, v, v)",
        &format!("04 5c ff fc 22 04 6c ff 04 6c ff {COMPARE} 28 ff fc f6 6c ff 14"),
    );
}

#[test]
fn the_result_of_instr_is_released() {
    check(
        "n = InStr(w, s)",
        &format!("f5 01 00 00 00 04 5c ff 6c 58 ff 46 28 ff {COMPARE} 18 ff fc 22 71 54 ff 35 18 ff 14"),
    );
    check(
        "If InStr(v, \"a\") > 0 Then\nEnd If",
        &format!(
            "f5 01 00 00 00 04 6c ff 3a 28 ff 00 00 {COMPARE} 18 ff 28 08 ff 00 00 5d fb 74 \
             35 18 ff 1c 24 00 14"
        ),
    );
    check(
        "v = InStr(v, w) + 1",
        &format!(
            "f5 01 00 00 00 04 6c ff 04 5c ff {COMPARE} 28 ff 28 18 ff 01 00 fb 94 08 ff \
             fc f6 6c ff 35 28 ff 14"
        ),
    );
    check(
        "G InStr(w, v)",
        &format!("f5 01 00 00 00 04 5c ff 04 6c ff {COMPARE} 28 ff 25 0a 00 00 10 00 35 28 ff 14"),
    );
    check(
        "v = InStr(w & v, v & w)",
        &format!(
            "f5 01 00 00 00 04 5c ff 04 6c ff fb ef 28 ff 04 6c ff 04 5c ff fb ef 18 ff {COMPARE} \
             08 ff fc f6 6c ff 36 04 00 18 ff 28 ff 14"
        ),
    );
}

#[test]
fn what_is_not_implemented_is_refused() {
    for body in ["v = Len(Empty)", "v = Sgn(w)", "v = CVar(s & s)", "v = CVar((w))"] {
        assert_eq!(code(body), Err(LowerErrorKind::UnsupportedNode), "{body}");
    }
}
