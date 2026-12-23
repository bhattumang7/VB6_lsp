//! A name used with a type-declaration character is declared with that type, and a name is not
//! used before it is declared in its procedure.

use vb6_engine::session::Session;

const SUB_OR_FUNCTION_NOT_DEFINED: u32 = 35;
const DUPLICATE_DECLARATION: u32 = 40095;
const TYPE_CHARACTER_MISMATCH: u32 = 40102;
const VARIABLE_NOT_DEFINED: u32 = 40111;

/// Checks that `src` gives exactly the errors `want`: each a code, a piece of the text, which
/// occurrence of it, and the length marked from its start.
fn check(src: &str, want: &[(u32, &str, usize, u32)]) {
    let session = Session::from_sources(vec![("m.bas".to_string(), src.as_bytes().to_vec())]);
    let found: Vec<_> = session.diagnostics(0).iter().map(|d| (d.code, d.span.start, d.span.len)).collect();
    let want: Vec<_> = want
        .iter()
        .map(|(code, text, nth, len)| (*code, src.match_indices(text).nth(*nth).expect(text).0 as u32, *len))
        .collect();
    assert_eq!(found, want, "{src}");
}

fn mismatch(src: &str, use_: &str) {
    check(src, &[(TYPE_CHARACTER_MISMATCH, use_, 0, use_.len() as u32)]);
}

#[test]
fn the_character_of_a_variable_is_that_of_its_type() {
    for (ty, right) in [
        ("Integer", "%"), ("Long", "&"), ("Single", "!"), ("Double", "#"), ("String", "$"), ("Currency", "@"),
        ("String * 5", "$"), ("Byte", ""), ("Boolean", ""), ("Date", ""), ("Object", ""), ("Variant", ""), ("Collection", ""),
    ] {
        for character in ["%", "&", "!", "#", "$", "@"] {
            let src = format!("Option Explicit\nSub S()\n    Dim a As {ty}, q As Variant\n    q = a{character}\nEnd Sub\n");
            if character == right {
                check(&src, &[]);
            } else {
                mismatch(&src, &format!("a{character}\nEnd")[..2]);
            }
        }
    }
}

#[test]
fn every_kind_of_declaration_is_checked() {
    for (src, use_) in [
        ("Dim m As Double\nSub S()\n    m% = 1\nEnd Sub\n", "m%"),
        ("Sub S(a As Long)\n    a% = 1\nEnd Sub\n", "a%"),
        ("Sub S(ParamArray a())\n    a%(0) = 1\nEnd Sub\n", "a%"),
        ("Sub S()\n    Dim a(3) As Long\n    a%(1) = 1\nEnd Sub\n", "a%"),
        ("Sub S()\n    ReDim a(3) As Long\n    a%(1) = 1\nEnd Sub\n", "a%"),
        ("Sub S()\n    Dim a As Long\n    For a% = 1 To 2\n    Next a\nEnd Sub\n", "a%"),
        ("Sub S()\n    Dim a%\n    a& = 1\nEnd Sub\n", "a&"),
        ("Sub S()\n    Static a As Long\n    a% = 1\nEnd Sub\n", "a%"),
        ("Const c As Long = 1\nSub S()\n    Dim a\n    a = c%\nEnd Sub\n", "c%"),
        ("Function F() As Long\n    F% = 1\nEnd Function\n", "F%"),
        ("Function F() As Long\nEnd Function\nSub S()\n    Dim a\n    a = F%()\nEnd Sub\n", "F%"),
        ("Property Get P() As Long\nEnd Property\nSub S()\n    Dim a\n    a = P%\nEnd Sub\n", "P%"),
        ("Sub T(a)\nEnd Sub\nSub S()\n    T% 1\nEnd Sub\n", "T%"),
    ] {
        mismatch(src, use_);
        mismatch(&format!("Option Explicit\n{src}"), use_);
    }
    for src in [
        "Dim m As Double\nSub S()\n    m# = 1\nEnd Sub\n",
        "Sub S()\n    Dim a(3) As Long\n    a&(1) = 1\nEnd Sub\n",
        "Function F() As Long\n    F& = 1\nEnd Function\n",
        "Function F$()\n    F$ = \"a\"\n    F = F$()\nEnd Function\n",
    ] {
        check(src, &[]);
    }
}

#[test]
fn every_wrong_use_is_reported_and_the_right_ones_are_not() {
    check(
        "Sub S()\n    Dim a As Long\n    a% = 1\n    a& = 2\n    a = a!\nEnd Sub\n",
        &[(TYPE_CHARACTER_MISMATCH, "a%", 0, 2), (TYPE_CHARACTER_MISMATCH, "a!", 0, 2)],
    );
}

#[test]
fn a_declaration_without_a_type_has_the_type_of_its_letter() {
    let with = |def: &str, dim: &str, use_: &str| format!("{def}\nSub S()\n    Dim {dim}\n    {use_} = 1\nEnd Sub\n");
    check(&with("DefInt A-Z", "x", "x%"), &[]);
    check(&with("DefInt A-Z", "x(2)", "x%(1)"), &[]);
    check(&with("DefInt A-Z", "x As Long", "x&"), &[]);
    mismatch(&with("DefInt A-Z", "x", "x&"), "x&");
    mismatch(&with("DefInt A-Z", "x As Variant", "x%"), "x%");
    mismatch(&with("DefInt A-B", "x", "x%"), "x%");
    mismatch("DefInt A-Z\nFunction F()\n    F& = 1\nEnd Function\n", "F&");
    check("DefInt A-Z\nSub S(p)\n    p% = 1\nEnd Sub\n", &[]);
}

#[test]
fn the_first_use_of_an_undeclared_name_gives_its_type() {
    mismatch("Sub S()\n    x% = 1\n    x& = 2\nEnd Sub\n", "x&");
    mismatch("Sub S()\n    x = 1\n    x% = 2\nEnd Sub\n", "x%");
    mismatch("DefInt A-Z\nSub S()\n    x = 1\n    x& = 2\nEnd Sub\n", "x&");
    check("Sub S()\n    x% = 1\n    x = 2\n    X% = 3\nEnd Sub\n", &[]);
    check("DefInt A-Z\nSub S()\n    x = 1\n    x% = 2\nEnd Sub\n", &[]);
    // Each procedure has its own.
    check("Sub S()\n    x% = 1\nEnd Sub\nSub T()\n    x& = 1\nEnd Sub\n", &[]);
}

#[test]
fn a_declaration_after_a_use_is_the_second_one() {
    for before in ["x = 1", "x% = 1", "If True Then x = 1", "y = x", "For x = 1 To 2: Next"] {
        for dim in ["Dim x As Long", "Static x As Long", "Const x = 5"] {
            let src = format!("Sub S()\n    {before}\n    {dim}\nEnd Sub\n");
            let item = format!("{} ", &dim[..dim.find('x').unwrap() - 1]);
            let at = src.find(&item).unwrap() + item.len();
            let session = Session::from_sources(vec![("m.bas".to_string(), src.as_bytes().to_vec())]);
            let found: Vec<_> = session
                .diagnostics(0)
                .iter()
                .filter(|d| d.code != TYPE_CHARACTER_MISMATCH && d.code != 57082)
                .map(|d| (d.code, d.span.start, d.span.len))
                .collect();
            assert_eq!(found, vec![(DUPLICATE_DECLARATION, at as u32, 1)], "{src}");
        }
    }
}

#[test]
fn a_use_of_a_name_declared_outside_counts_as_well() {
    for outside in ["Private x As Long\n", "Const x = 1\n", "Function x()\nEnd Function\n", "Enum E\n    x\nEnd Enum\n"] {
        let src = format!("Option Explicit\n{outside}Sub S()\n    Dim y\n    y = x\n    Dim x As Long\nEnd Sub\n");
        check(&src, &[(DUPLICATE_DECLARATION, "x As Long\nEnd Sub", 0, 1)]);
        // Without the earlier use the local hides it.
        check(&format!("Option Explicit\n{outside}Sub S()\n    Dim x As Long\n    x = 1\nEnd Sub\n"), &[]);
    }
}

#[test]
fn a_use_with_no_meaning_is_reported_itself() {
    check(
        "Option Explicit\nSub S()\n    x = 1\n    Dim x As Long\nEnd Sub\n",
        &[(VARIABLE_NOT_DEFINED, "x = 1", 0, 1)],
    );
    check("Sub S()\n    x(1) = 1\n    Dim x(3) As Long\nEnd Sub\n", &[(SUB_OR_FUNCTION_NOT_DEFINED, "x(1)", 0, 1)]);
}

#[test]
fn a_declaration_before_every_use_is_fine() {
    check("Sub S()\n    Dim x As Long\n    x = 1\nEnd Sub\n", &[]);
    check("Sub S()\n    If True Then\n        Dim x As Long\n    End If\n    x = 1\nEnd Sub\n", &[]);
    check("Sub S()\nx:\n    Dim x As Long\n    GoTo x\nEnd Sub\n", &[]);
    check("Sub S(p)\n    p = 1\n    Dim p\nEnd Sub\n", &[(DUPLICATE_DECLARATION, "p\nEnd", 0, 1)]);
    check("Function F()\n    F = 1\n    Dim F\nEnd Function\n", &[(DUPLICATE_DECLARATION, "F\nEnd", 0, 1)]);
}
