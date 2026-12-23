//! A `String` read from a class instance and not handed to a `String`
//! variable stays in a temporary until the statement is done with it.

use std::collections::HashMap;

use vb6_codegen::{lower_module_with_classes, LowerError, LowerErrorKind};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind_with_classes, ClassMemberSlot, ExternalClass};

/// The code of a procedure with the class instance `o`, the `String`s `s` and
/// `t`, the `Long` `n` and the `String` array `a`.
fn code(statement: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let source = format!(
        "Sub S()\nDim o As New Class1\nDim s As String\nDim t As String\nDim n As Long\n\
         Dim a(3) As String\n{statement}\nEnd Sub\n"
    );
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let members = vec![ClassMemberSlot::Field {
        name: "f".into(),
        vba_type: vb6_sema::sema::VbaType::String,
        is_object: false,
    }];
    let classes: HashMap<String, ExternalClass> =
        [("class1".to_string(), ExternalClass { members })].into_iter().collect();
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &classes);
    lower_module_with_classes(&module, &arena, 0x0008, &classes)
        .map(|mut lowered| lowered.procs.remove(0).code)
        .map_err(|error: LowerError| error.kind)
}

fn bytes(text: &str) -> Vec<u8> {
    text.split_whitespace().map(|b| u8::from_str_radix(b, 16).unwrap()).collect()
}

/// The read of `o.f` into the temporary at `temp`, up to the load.
fn get(temp: &str) -> String {
    format!("04 {temp} 04 78 ff 24 00 00 0d 1c 00 01 00")
}

#[track_caller]
fn check(statement: &str, expected: String) {
    assert_eq!(code(statement), Ok(bytes(&expected)), "{statement}");
}

#[test]
fn a_string_variable_takes_the_string_over() {
    check("s = o.F", format!("{} 3e 4c ff 31 74 ff 14", get("4c ff")));
    check("s = (o.F)", format!("{} 3e 4c ff 31 74 ff 14", get("4c ff")));
}

#[test]
fn a_joined_string_is_released_after_the_statement() {
    check("s = o.F & t", format!("{} 6c 4c ff 6c 70 ff 2a 31 74 ff 2f 4c ff 14", get("4c ff")));
    check(
        "s = o.F & o.F",
        format!(
            "{} 6c 4c ff {} 6c 48 ff 2a 31 74 ff 32 04 00 4c ff 48 ff 14",
            get("4c ff"),
            get("48 ff")
        ),
    );
}

/// The temporary of the read comes ahead of the one the number is converted
/// in, though the number is used first.
#[test]
fn the_read_takes_its_temporary_before_the_join() {
    check(
        "s = n & o.F",
        format!(
            "6c 6c ff fb fe 23 48 ff {} 6c 4c ff 2a 31 74 ff 32 04 00 48 ff 4c ff 14",
            get("4c ff")
        ),
    );
    check(
        "s = t & o.F & n & o.F",
        format!(
            "6c 70 ff {} 6c 4c ff 2a 23 48 ff 6c 6c ff fb fe 23 44 ff 2a 23 3c ff {} 6c 40 ff 2a \
             31 74 ff 32 0a 00 4c ff 48 ff 44 ff 3c ff 40 ff 14",
            get("4c ff"),
            get("40 ff")
        ),
    );
}

#[test]
fn a_string_converted_to_a_number_is_released_after_the_store() {
    let expected = format!("{} 6c 4c ff 50 71 6c ff 2f 4c ff 14", get("4c ff"));
    check("n = o.F", expected.clone());
    check("n = CLng(o.F)", expected);
}

#[test]
fn an_element_takes_a_copy() {
    check(
        "a(1) = o.F",
        format!("{} 6c 4c ff f5 01 00 00 00 04 54 ff 3b 2f 4c ff 14", get("4c ff")),
    );
    check(
        "a(1) = o.F & t",
        format!(
            "{} 6c 4c ff 6c 70 ff 2a 23 48 ff f5 01 00 00 00 04 54 ff 3b 32 04 00 4c ff 48 ff 14",
            get("4c ff")
        ),
    );
}

#[test]
fn a_parenthesized_new_string_is_moved_too() {
    for (plain, grouped) in [("s = t & t", "s = (t & t)"), ("s = n", "s = (n)")] {
        assert_eq!(code(grouped), code(plain), "{grouped}");
    }
}

/// A comparison in a condition releases what it read before the branch.
#[test]
fn a_compared_string_is_released_before_the_branch() {
    check(
        "If o.F = t Then\nEnd If",
        format!("{} 6c 4c ff 6c 70 ff fb 30 2f 4c ff 1c 1c 00 14", get("4c ff")),
    );
    check(
        "If o.F = o.F Then\nEnd If",
        format!(
            "{} 6c 4c ff {} 6c 48 ff fb 30 32 04 00 4c ff 48 ff 1c 2e 00 14",
            get("4c ff"),
            get("48 ff")
        ),
    );
    check(
        "If o.F = t & s & t Then\nEnd If",
        format!(
            "{} 6c 4c ff 6c 70 ff 6c 74 ff 2a 23 48 ff 6c 70 ff 2a 23 44 ff fb 30 \
             32 06 00 48 ff 4c ff 44 ff 1c 30 00 14",
            get("4c ff")
        ),
    );
}

#[test]
fn a_string_measured_or_compared_for_a_number_is_released_after_the_store() {
    check("n = Len(o.F)", format!("{} 6c 4c ff 4a 71 6c ff 2f 4c ff 14", get("4c ff")));
    check(
        "n = (o.F = t)",
        format!("{} 6c 4c ff 6c 70 ff fb 30 e7 71 6c ff 2f 4c ff 14", get("4c ff")),
    );
}

/// Where the statement would not release the temporary, the read is refused.
#[test]
fn other_uses_of_the_string_are_refused() {
    for statement in [
        "s = CStr(o.F)",
        "Print #1, t & o.F",
    ] {
        let result = code(statement);
        assert!(result.is_err(), "{statement}: {result:?}");
    }
}

/// A join is a new string. Only the `String` variable being assigned takes it
/// over; used any other way it would never be released.
#[test]
fn a_join_that_nothing_would_release_is_refused() {
    for statement in [
        "n = s & t",
        "n = CLng(s & t)",
        "n = -(s & t)",
        "n = (s + t) + 1",
    ] {
        assert_eq!(code(statement), Err(LowerErrorKind::UnsupportedNode), "{statement}");
    }
}

/// A join inside another, on either side, is kept like any other new string.
/// Both sides are evaluated before either is kept.
#[test]
fn a_join_inside_a_join_is_kept_and_released() {
    check(
        "s = t & (n & o.F)",
        format!(
            "6c 70 ff 6c 6c ff fb fe 23 48 ff {} 6c 4c ff 2a 23 44 ff 2a 31 74 ff \
             32 06 00 48 ff 4c ff 44 ff 14",
            get("4c ff")
        ),
    );
    assert_eq!(code("s = (s & t) + t"), code("s = s & t & t"));
    assert_eq!(code("s = (s & t) & (t)"), code("s = s & t & t"));
}

/// `+` joins strings as `&` does, so its result is moved in too.
#[test]
fn strings_added_are_moved_into_the_variable() {
    assert_eq!(code("s = s + t"), code("s = s & t"));
}

#[test]
fn a_printed_string_field_is_released_after_the_statement() {
    check("Print #1, o.F", format!("{} 6c 4c ff f4 01 ff 0e 02 00 0c 00 2f 4c ff 14", get("4c ff")));
}

/// The reads of both strings come in source order; the second string is listed
/// for release ahead of the first.
#[test]
fn a_string_searched_by_instr_is_released_after_the_statement() {
    check(
        "n = InStr(o.F, o.F)",
        format!(
            "f5 01 00 00 00 {} 6c 4c ff {} 6c 48 ff f5 00 00 00 00 fe fd 71 6c ff \
             32 04 00 48 ff 4c ff 14",
            get("4c ff"),
            get("48 ff")
        ),
    );
    check(
        "n = InStr(t & s, o.F)",
        format!(
            "f5 01 00 00 00 6c 70 ff 6c 74 ff 2a 23 48 ff {} 6c 4c ff f5 00 00 00 00 fe fd \
             71 6c ff 32 04 00 4c ff 48 ff 14",
            get("4c ff")
        ),
    );
}
/// The subject of a `Select Case` takes the read's string over, as a variable
/// does: the temporary of the read is emptied, and nothing is released. It is
/// taken ahead of the subject's own temporary.
#[test]
fn a_selected_string_is_moved_into_the_subject() {
    let subject = format!("{} 3e 4c ff 31 48 ff", get("4c ff"));
    check("Select Case o.F\nEnd Select", format!("{subject} 14"));
    check(
        "Select Case (o.F)\nCase t\nEnd Select",
        format!("{subject} 6c 48 ff 6c 70 ff fb 30 1c 1f 00 14"),
    );
    // The clause is a statement of its own and takes the temporary of the read
    // again, keeping its string there until the comparison is made.
    check(
        "Select Case o.F\nCase o.F\nEnd Select",
        format!("{subject} 6c 48 ff {} 6c 4c ff fb 30 2f 4c ff 1c 30 00 14", get("4c ff")),
    );
}

#[test]
fn a_static_string_variable_takes_the_string_over() {
    check(
        "Static x As String\nx = o.F",
        format!("{} 3e 4c ff 5f 08 00 04 00 fd 87 00 00 14", get("4c ff")),
    );
}
