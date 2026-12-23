//! `ByVal` written at an argument of a call.

mod common;

use common::session;

const TYPE_MISMATCH: u32 = 13;
const ARRAY_MUST_BE_BYREF: u32 = 40096;

const PROCEDURES: &str = "Public Sub R(a As Long, Optional b As Long)
End Sub
Public Sub V(ByVal a As Long, Optional b As Long)
End Sub
Public Function Fr(a As Long) As Long
End Function
Public Sub Arr(a() As Long)
End Sub
Public Sub Pa(ByVal n As Long, ParamArray a())
End Sub
Public Property Get P(a As Long) As Long
End Property
Public Property Let P(a As Long, ByVal n As Long)
End Property
Public Property Get Q(ByVal a As Long) As Long
End Property
Public Property Let Q(ByVal a As Long, ByVal n As Long)
End Property
";
const DECLARES: &str = "Public Declare Sub Dr Lib \"x\" (a As Long)
Public Declare Sub Da Lib \"x\" (a As Any)
Public Declare Sub Dv Lib \"x\" (ByVal a As Long)
Public Declare Sub Dl Lib \"x\" (a() As Long)
";
const CLASS: &str = "Public Sub M(a As Long)
End Sub
Public Sub N(ByVal a As Long)
End Sub
";

/// The errors of `line`, each with the text it is marked at. The procedures it calls are in the
/// module itself (`own`) or in another one.
fn errors(line: &str, own: bool) -> Vec<(u32, String)> {
    let caller = format!(
        "Public Sub Caller(o As Object, c As clsA)\n    Dim x As Long, n As Long, ar() As Long\n    {line}\nEnd Sub\n"
    );
    let (main, other) = if own {
        (format!("{DECLARES}{PROCEDURES}{caller}"), String::new())
    } else {
        (caller, format!("{DECLARES}{PROCEDURES}"))
    };
    let s = session(&[("clsA.cls", CLASS), ("modMain.bas", &main), ("modOther.bas", &other)]);
    s.diagnostics(1)
        .iter()
        .map(|d| (d.code, main[d.span.start as usize..(d.span.start + d.span.len) as usize].to_string()))
        .collect()
}

fn check(line: &str, expected: &[(u32, &str)]) {
    let expected: Vec<(u32, String)> = expected.iter().map(|(code, at)| (*code, at.to_string())).collect();
    for own in [true, false] {
        assert_eq!(errors(line, own), expected, "{line} (own procedures: {own})");
    }
}

#[test]
fn a_by_ref_parameter_does_not_take_by_val() {
    for line in ["R ByVal x", "Call R(ByVal x)", "n = Fr(ByVal x)", "R n, ByVal x", "V n, ByVal x", "n = P(ByVal x)", "P(ByVal x) = 1"] {
        check(line, &[(TYPE_MISMATCH, "x")]);
    }
    check("R ByVal x + 1", &[(TYPE_MISMATCH, "x + 1")]);
    check("R ByVal x, ByVal n", &[(TYPE_MISMATCH, "x")]);
}

#[test]
fn a_by_val_parameter_takes_it_without_effect() {
    for line in ["V ByVal x", "Call V(ByVal x, n)", "Pa ByVal x", "n = Q(ByVal x)", "Q(ByVal x) = 1", "V x", "R x"] {
        check(line, &[]);
    }
}

#[test]
fn a_named_argument_is_that_of_the_parameter_it_names() {
    check("V b:=n, a:=ByVal x", &[]);
    check("V b:=ByVal n, a:=x", &[(TYPE_MISMATCH, "n")]);
}

#[test]
fn a_declare_takes_the_value() {
    for line in ["Dr ByVal x", "Da ByVal x", "Dv ByVal x", "Da ByVal 0&"] {
        check(line, &[]);
    }
}

#[test]
fn an_array_is_never_passed_by_value() {
    check("Arr ByVal ar", &[(ARRAY_MUST_BE_BYREF, "ar")]);
    check("Dl ByVal ar", &[(ARRAY_MUST_BE_BYREF, "ar")]);
}

#[test]
fn the_arguments_of_a_param_array_take_no_by_val() {
    check("Pa 1, ByVal x", &[(TYPE_MISMATCH, "x")]);
    check("Pa 1, n, ByVal x", &[(TYPE_MISMATCH, "x")]);
}

#[test]
fn a_method_is_checked_and_a_late_bound_one_never_takes_it() {
    check("c.M ByVal x", &[(TYPE_MISMATCH, "x")]);
    check("c.N ByVal x", &[]);
    check("o.M ByVal x", &[(TYPE_MISMATCH, "x")]);
    check("n = o.F(ByVal x)", &[(TYPE_MISMATCH, "x")]);
    check("o.M x", &[]);
}
