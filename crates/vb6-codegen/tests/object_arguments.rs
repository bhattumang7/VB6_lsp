//! An object passed `ByVal` to a standard module's procedure is kept in a
//! temporary of its own, which holds a reference until the statement releases
//! it.

mod common;

use std::collections::HashMap;

use common::{bytes, lower};
use vb6_codegen::{lower_module_with_classes, LowerErrorKind};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind_with_classes, ClassMemberSlot, ExternalClass, VbaType};

const PROCEDURES: &str = "Dim m As Object\n\
    Sub T(ByVal a As Object)\nEnd Sub\nSub U(ByVal a As Object, ByVal b As Object)\nEnd Sub\n\
    Sub W(ByVal s As String, ByVal a As Object)\nEnd Sub\n\
    Function F(ByVal a As Object) As Long\nEnd Function\nFunction G() As Object\nEnd Function\n";

const DECLARATIONS: &str = "Dim o As Object, p As Object, n As Long, s As String, v As Variant\n\
    Static st As Object\n";

fn compile(statement: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "{PROCEDURES}Sub S(r As Object, ByVal bv As Object)\n{DECLARATIONS}{statement}\nEnd Sub\n"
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
fn a_variable_of_any_storage_is_held_in_a_temporary() {
    check(&[
        ("T o", "6c 78 ff fd 9c 58 ff 0a 00 00 04 00 1a 58 ff 14"),
        ("Call T(o)", "6c 78 ff fd 9c 58 ff 0a 00 00 04 00 1a 58 ff 14"),
        ("T r", "80 0c 00 fd 9c 58 ff 0a 00 00 04 00 1a 58 ff 14"),
        ("T bv", "6c 10 00 fd 9c 58 ff 0a 00 00 04 00 1a 58 ff 14"),
        ("T m", "94 08 00 00 00 fd 9c 58 ff 0a 00 00 04 00 1a 58 ff 14"),
        ("T st", "5f 08 00 04 00 8a 00 00 fd 9c 58 ff 0a 00 00 04 00 1a 58 ff 14"),
    ]);
}

/// The temporaries are taken in parameter order and released together.
#[test]
fn several_temporaries_are_released_by_one_instruction() {
    check(&[
        (
            "U o, p",
            "6c 74 ff fd 9c 54 ff 6c 78 ff fd 9c 58 ff 0a 00 00 08 00 29 04 00 58 ff 54 ff 14",
        ),
        (
            "U o, o",
            "6c 78 ff fd 9c 54 ff 6c 78 ff fd 9c 58 ff 0a 00 00 08 00 29 04 00 58 ff 54 ff 14",
        ),
        (
            "n = F(o) + F(p)",
            "6c 78 ff fd 9c 58 ff 5e 00 00 04 00 6c 74 ff fd 9c 54 ff 5e 00 00 04 00 aa 71 70 ff \
             29 04 00 58 ff 54 ff 14",
        ),
    ]);
}

#[test]
fn a_later_statement_takes_the_temporary_again() {
    check(&[(
        "T o\nT p",
        "6c 78 ff fd 9c 58 ff 0a 00 00 04 00 1a 58 ff \
         6c 74 ff fd 9c 58 ff 0a 00 00 04 00 1a 58 ff 14",
    )]);
}

#[test]
fn strings_are_released_before_objects() {
    check(&[(
        "W s & s, o",
        "6c 78 ff fd 9c 54 ff 6c 6c ff 6c 6c ff 2a 23 58 ff 0a 00 00 08 00 2f 58 ff 1a 54 ff 14",
    )]);
}

#[test]
fn the_release_follows_the_use_of_the_result() {
    check(&[
        ("n = F(o)", "6c 78 ff fd 9c 58 ff 5e 00 00 04 00 71 70 ff 1a 58 ff 14"),
        (
            "If F(o) Then\nEnd If",
            "6c 78 ff fd 9c 58 ff 5e 00 00 04 00 fc 52 1a 58 ff 1c 14 00 14",
        ),
        (
            "If F(o) = 1 Then\nEnd If",
            "6c 78 ff fd 9c 58 ff 5e 00 00 04 00 f5 01 00 00 00 c7 1a 58 ff 1c 18 00 14",
        ),
        (
            "Do While F(o)\nLoop",
            "6c 78 ff fd 9c 58 ff 5e 00 00 04 00 fc 52 1a 58 ff 1c 17 00 1e 00 00 14",
        ),
        (
            "Select Case F(o)\nCase 1\nEnd Select",
            "6c 78 ff fd 9c 58 ff 5e 00 00 04 00 71 54 ff 1a 58 ff 6c 54 ff f5 01 00 00 00 c7 \
             1c 1e 00 14",
        ),
        (
            "Print #1, F(o)",
            "6c 78 ff fd 9c 58 ff 5e 00 00 04 00 f4 01 ff 0e 01 00 0c 00 1a 58 ff 14",
        ),
    ]);
}

#[test]
fn other_sources_and_unreleasing_statements_are_refused() {
    for statement in [
        "T Nothing",
        "T G()",
        "T (o)",
        "T(o)",
        "T v",
        "T n",
        "For n = F(o) To 2\nNext",
        "v = Array(F(o))",
    ] {
        assert_eq!(compile(statement), Err(LowerErrorKind::UnsupportedNode), "{statement}");
    }
}

/// The code of the last procedure of `source`, with a class `Class1` whose
/// `Sub M` takes two objects `ByVal`.
fn compile_with_class(source: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let method = ClassMemberSlot::Method {
        name: "M".to_string(),
        ret_type: None,
        params: vec![(VbaType::Object, true), (VbaType::Object, true)],
    };
    let classes: HashMap<String, ExternalClass> =
        [("class1".to_string(), ExternalClass { members: vec![method] })].into();
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &classes);
    lower_module_with_classes(&module, &arena, 0x0008, &classes)
        .map(|mut lowered| lowered.procs.pop().expect("S").code)
        .map_err(|error| error.kind)
}

#[track_caller]
fn check_with_class(cases: &[(&str, &str)]) {
    for (statement, expected) in cases {
        let source = format!(
            "Dim k As New Class1\nDim j As Class1\nSub T(ByVal a As Object)\nEnd Sub\n\
             Sub S(r As Object, ByVal bv As Object)\nDim c As New Class1\n\
             Dim x As New Class1, w As Class1, o As Object\n{statement}\nEnd Sub\n"
        );
        assert_eq!(compile_with_class(&source), Ok(bytes(expected)), "{statement}");
    }
}

/// The variable of a class is loaded as it stands; an `As New` one is created
/// first when it is `Nothing`.
#[test]
fn a_variable_declared_with_a_class_is_held_and_released() {
    check_with_class(&[
        ("T w", "6c 70 ff fd 9c 68 ff 0a 00 00 04 00 1a 68 ff 14"),
        ("T x", "04 74 ff 56 00 00 fd 9c 68 ff 0a 01 00 04 00 1a 68 ff 14"),
        ("T j", "94 08 00 04 00 fd 9c 68 ff 0a 00 00 04 00 1a 68 ff 14"),
        ("T k", "07 08 00 00 00 56 00 00 fd 9c 68 ff 0a 01 00 04 00 1a 68 ff 14"),
    ]);
}

/// A method call holds and releases the same sources, two by one instruction.
#[test]
fn a_method_call_holds_every_kind_of_variable() {
    check_with_class(&[
        (
            "c.M o, x",
            "04 74 ff 56 00 00 fd 9c 64 ff 6c 6c ff fd 9c 68 ff \
             04 78 ff 24 00 00 0d 1c 00 01 00 29 04 00 68 ff 64 ff 14",
        ),
        (
            "c.M w, j",
            "94 08 00 04 00 fd 9c 64 ff 6c 70 ff fd 9c 68 ff \
             04 78 ff 24 00 00 0d 1c 00 01 00 29 04 00 68 ff 64 ff 14",
        ),
        (
            "c.M k, r",
            "80 0c 00 fd 9c 64 ff 07 08 00 00 00 56 00 00 fd 9c 68 ff \
             04 78 ff 24 00 00 0d 1c 00 01 00 29 04 00 68 ff 64 ff 14",
        ),
        (
            "c.M bv, bv",
            "6c 10 00 fd 9c 64 ff 6c 10 00 fd 9c 68 ff \
             04 78 ff 24 00 00 0d 1c 00 01 00 29 04 00 68 ff 64 ff 14",
        ),
    ]);
}
