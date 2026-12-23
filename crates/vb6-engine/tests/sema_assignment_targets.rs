//! What a statement can store a value into.

use vb6_engine::session::Session;

const ASSIGNMENT_TO_ARRAY: u32 = 40093;
const VARIABLE_REQUIRED: u32 = 40120;
const ASSIGNMENT_TO_FUNCTION: u32 = 40148;
const ASSIGNMENT_TO_CONSTANT: u32 = 57082;

const DECLARATIONS: &str = "Option Explicit
Private Type Rec
    n As Long
    s As String
    a(3) As Long
    v As Variant
End Type
Private Enum Colour
    Red = 1
End Enum
Private Const Limit As Long = 1
Private Const Title As String = \"t\"
Private num As Long, txt As String, fixt As String * 4, vrt As Variant, obj As Object, coll As Collection
Private arr(3) As Long, dyn() As Long, byts() As Byte, strs() As String, vars(3) As Variant, r As Rec, rs(2) As Rec
Private Function Fn() As Long
End Function
Private Function FnV() As Variant
End Function
Private Function FnO() As Object
End Function
Private Function FnA(ByVal i As Long, Optional ByVal j As Long) As String
End Function
Private Function FnR() As Rec
End Function
Private Function FnE() As Colour
End Function
Private Sub S()
";

/// The part of an expression an error is marked at: a member is marked at its own name.
fn marked(expression: &str) -> &str {
    if expression.ends_with(')') {
        return expression;
    }
    expression.rsplit(['.', '!']).next().unwrap()
}

/// Checks the errors of one line of a procedure: each a code and the text marked.
fn check(line: &str, want: &[(u32, &str)]) {
    let src = format!("{DECLARATIONS}    {line}\nEnd Sub\n");
    let start = DECLARATIONS.len() + 4;
    let session = Session::from_sources(vec![("m.bas".to_string(), src.as_bytes().to_vec())]);
    let found: Vec<_> = session
        .diagnostics(0)
        .iter()
        .map(|d| (d.code, &src[d.span.start as usize..(d.span.start + d.span.len) as usize], d.span.start as usize >= start))
        .collect();
    let want: Vec<_> = want.iter().map(|(code, text)| (*code, *text, true)).collect();
    assert_eq!(found, want, "{line}");
}

#[test]
fn a_loop_counts_with_a_variable() {
    for var in ["num", "vrt", "arr(1)", "vars(1)", "r.n", "r.a(1)"] {
        check(&format!("For {var} = 1 To 2: Next"), &[]);
    }
    for var in ["Limit", "Red", "Fn", "vrt(1)", "obj(1)", "obj.P", "obj.P.Q", "obj.P(1)", "obj!P"] {
        check(&format!("For {var} = 1 To 2: Next"), &[(VARIABLE_REQUIRED, marked(var))]);
    }
    check("With obj: For .P = 1 To 2: Next: End With", &[(VARIABLE_REQUIRED, "P")]);
    check("With r: For .n = 1 To 2: Next: End With", &[]);
}

#[test]
fn a_loop_over_a_collection_needs_a_variable() {
    for var in ["vrt", "obj", "vars(1)", "r.v"] {
        check(&format!("For Each {var} In coll: Next"), &[]);
    }
    for var in ["Limit", "FnV", "vrt(1)", "obj.P"] {
        check(&format!("For Each {var} In coll: Next"), &[(VARIABLE_REQUIRED, marked(var))]);
    }
}

#[test]
fn reading_a_file_needs_a_variable() {
    for statement in ["Line Input #1, ", "Input #1, ", "Get #1, , "] {
        for target in ["txt", "vrt", "vrt(1)", "vars(1)", "r.s", "strs(1)", "fixt"] {
            check(&format!("{statement}{target}"), &[]);
        }
        for target in ["Title", "Fn", "FnA(1)", "Chr$(65)", "vbCr", "obj.P"] {
            check(&format!("{statement}{target}"), &[(VARIABLE_REQUIRED, marked(target))]);
        }
    }
    check("Input #1, num, Limit, txt, Fn", &[(VARIABLE_REQUIRED, "Limit"), (VARIABLE_REQUIRED, "Fn")]);
    check("Get #1, , (num)", &[]);
    check("Get #1, , arr", &[]);
    for value in ["5", "\"abc\"", "num + 1", "-num", "(Limit)"] {
        check(&format!("Get #1, , {value}"), &[(VARIABLE_REQUIRED, value)]);
        check(&format!("Put #1, , {value}"), &[]);
    }
}

#[test]
fn an_assignment_to_a_constant_keeps_its_own_error() {
    check("Limit = 2", &[(ASSIGNMENT_TO_CONSTANT, "Limit")]);
    check("Red = 2", &[(ASSIGNMENT_TO_CONSTANT, "Red")]);
}

#[test]
fn the_result_of_a_function_is_not_assigned() {
    for target in ["Fn", "FnA(1)", "FnA(1, 2)", "FnR", "FnE"] {
        check(&format!("{target} = vrt"), &[(ASSIGNMENT_TO_FUNCTION, target)]);
    }
    check("FnV = 1", &[]);
    check("FnO = 1", &[]);
    let own = "Function F(Optional ByVal n As Long) As Long\n    F = 1\n    F(1) = 2\nEnd Function\n";
    let session = Session::from_sources(vec![("m.bas".to_string(), own.as_bytes().to_vec())]);
    let found: Vec<_> = session.diagnostics(0).iter().map(|d| (d.code, d.span.start as usize, d.span.len)).collect();
    assert_eq!(found, vec![(ASSIGNMENT_TO_FUNCTION, own.find("F(1)").unwrap(), 4)]);
}

#[test]
fn an_array_takes_only_an_array_of_the_same_elements() {
    for value in ["1", "dyn", "vrt"] {
        check(&format!("arr = {value}"), &[(ASSIGNMENT_TO_ARRAY, "arr")]);
    }
    for value in ["dyn", "arr", "vrt", "FnV", "obj"] {
        check(&format!("dyn = {value}"), &[]);
    }
    for value in ["1", "txt", "num", "strs", "Limit + 1"] {
        check(&format!("dyn = {value}"), &[(ASSIGNMENT_TO_ARRAY, "dyn")]);
    }
    for value in ["txt", "\"a\"", "fixt", "byts", "vrt"] {
        check(&format!("byts = {value}"), &[]);
    }
    check("byts = 1", &[(ASSIGNMENT_TO_ARRAY, "byts")]);
    check("Set dyn = Nothing", &[(ASSIGNMENT_TO_ARRAY, "dyn")]);
    check("arr(1) = 1", &[]);
}

#[test]
fn a_length_is_that_of_a_string_a_variant_or_a_variable() {
    for function in ["Len", "LenB"] {
        for operand in ["num", "txt", "\"abc\"", "Title", "vrt", "vrt + 1", "FnV", "FnA(1)", "txt & num", "arr(1)", "r", "r.n", "rs(1)"] {
            check(&format!("vrt = {function}({operand})"), &[]);
        }
        for operand in ["5", "Limit", "Red", "Fn", "num + 1", "-num", "obj", "arr", "dyn"] {
            check(&format!("vrt = {function}({operand})"), &[(VARIABLE_REQUIRED, operand)]);
        }
    }
}
