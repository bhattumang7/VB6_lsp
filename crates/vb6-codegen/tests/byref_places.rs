//! Variables, array elements and record fields passed `ByRef`: the procedure
//! takes their address. A dynamic array whose element is passed is locked until
//! the statement ends.

mod common;

use std::collections::HashMap;

use common::{bytes, lower};
use vb6_codegen::{lower_module_with_classes, LowerErrorKind};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind_with_classes, ClassMemberSlot, ExternalClass, VbaType};

const MODULE: &str = "Dim m As Long, ms As String, mv As Variant, ma() As Long, mf(4) As Long\n\
    Type R\n n As Long\n t As String\n f As String * 5\n v As Variant\nEnd Type\n\
    Type Q\n n As Long\n t As String\n v As Variant\nEnd Type\n\
    Sub Rl(x As Long)\nEnd Sub\nSub Rs(x As String)\nEnd Sub\nSub Rv(x As Variant)\nEnd Sub\n\
    Sub R2(x As Long, y As Long)\nEnd Sub\nSub Ra(x() As Long)\nEnd Sub\nSub R2a(x() As Long, y() As Long)\nEnd Sub\n\
    Sub Sa(x() As String)\nEnd Sub\nSub Qa(x() As Q)\nEnd Sub\nFunction N(x As Long) As Long\nEnd Function\n";

fn compile(declarations: &str, statement: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "{MODULE}Sub S(p As Long, ByVal q As Long, pa() As Long, ps As String)\n\
         {declarations}\n{statement}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    match &lowered.result {
        Ok(_) => Ok(lowered.module().procs.last().expect("S").code.to_vec()),
        Err(error) => Err(*error),
    }
}

#[track_caller]
fn check(cases: &[(&str, &str, &str)]) {
    for (declarations, statement, expected) in cases {
        assert_eq!(compile(declarations, statement), Ok(bytes(expected)), "{statement}");
    }
}

#[test]
fn a_parameter_passed_on_gives_the_address_it_holds() {
    check(&[
        ("", "Rl p", "6c 0c 00 0a 00 00 04 00 14"),
        ("", "Rl q", "04 10 00 0a 00 00 04 00 14"),
        ("", "Rs ps", "6c 18 00 0a 00 00 04 00 14"),
    ]);
}

#[test]
fn a_module_variable_is_addressed_in_the_module() {
    check(&[
        ("", "Rl m", "07 08 00 00 00 0a 00 00 04 00 14"),
        ("", "Rs ms", "07 08 00 04 00 0a 00 00 04 00 14"),
        ("", "Rv mv", "07 08 00 08 00 0a 00 00 04 00 14"),
    ]);
}

#[test]
fn a_static_local_is_addressed_in_the_static_block() {
    check(&[("Static k As Long", "Rl k", "5f 08 00 04 00 06 00 00 0a 00 00 04 00 14")]);
}

#[test]
fn a_record_field_is_addressed_in_the_frame() {
    check(&[
        ("Dim r As Q", "Rl r.n", "04 64 ff 0a 00 00 04 00 14"),
        ("Dim r As Q", "Rs r.t", "04 68 ff 0a 00 00 04 00 14"),
        ("Dim r As Q", "Rv r.v", "04 6c ff 0a 00 00 04 00 14"),
    ]);
}

#[test]
fn an_element_of_a_dynamic_array_locks_it_until_the_statement_ends() {
    check(&[
        (
            "Dim a() As Long",
            "Rl a(1)",
            "f5 01 00 00 00 6c 78 ff 2e 74 ff 40 0a 00 00 04 00 2d 74 ff 14",
        ),
        (
            "Dim a() As Long",
            "Rl a(1, 2)",
            "f5 01 00 00 00 f5 02 00 00 00 6c 78 ff 2e 74 ff a8 02 00 0a 00 00 04 00 2d 74 ff 14",
        ),
        ("", "Rl ma(1)", "f5 01 00 00 00 94 08 00 18 00 2e 78 ff 40 0a 00 00 04 00 2d 78 ff 14"),
        ("", "Rl pa(1)", "f5 01 00 00 00 80 14 00 2e 78 ff 40 0a 00 00 04 00 2d 78 ff 14"),
        (
            "Dim a() As String",
            "Rs a(1)",
            "f5 01 00 00 00 6c 78 ff 2e 74 ff 40 0a 00 00 04 00 2d 74 ff 14",
        ),
        (
            "Dim a() As Variant",
            "Rv a(1)",
            "f5 01 00 00 00 6c 78 ff 2e 74 ff 40 0a 00 00 04 00 2d 74 ff 14",
        ),
    ]);
}

/// A fixed array cannot move, and a bracketed element is passed as a copy.
#[test]
fn an_element_that_cannot_move_or_is_copied_locks_nothing() {
    check(&[
        ("Dim a(3) As Long", "Rl a(1)", "f5 01 00 00 00 04 64 ff 40 0a 00 00 04 00 14"),
        ("", "Rl mf(1)", "f5 01 00 00 00 07 08 00 20 00 40 0a 00 00 04 00 14"),
        ("Dim a() As Long", "Rl (a(1))", "f5 01 00 00 00 6c 78 ff 9e 59 74 ff 0a 00 00 04 00 14"),
    ]);
}

/// Locks are taken and undone in the order of the arguments; an index's own
/// call locks before the element it indexes.
#[test]
fn several_locks_are_undone_in_the_order_taken() {
    check(&[
        (
            "Dim a() As Long",
            "R2 a(1), a(2)",
            "f5 02 00 00 00 6c 78 ff 2e 70 ff 40 f5 01 00 00 00 6c 78 ff 2e 74 ff 40 \
             0a 00 00 08 00 2d 74 ff 2d 70 ff 14",
        ),
        (
            "Dim a() As Long, b() As Long",
            "Rl a(N(b(1)))",
            "f5 01 00 00 00 6c 74 ff 2e 70 ff 40 5e 00 00 04 00 6c 78 ff 2e 6c ff 40 \
             0a 01 00 04 00 2d 70 ff 2d 6c ff 14",
        ),
    ]);
}

#[test]
fn a_lock_is_undone_after_the_result_is_stored_and_before_a_branch() {
    check(&[
        (
            "Dim a() As Long, l As Long",
            "l = N(a(1))",
            "f5 01 00 00 00 6c 78 ff 2e 70 ff 40 5e 00 00 04 00 71 74 ff 2d 70 ff 14",
        ),
        (
            "Dim a() As Long",
            "If N(a(1)) > 0 Then\nEnd If",
            "f5 01 00 00 00 6c 78 ff 2e 74 ff 40 5e 00 00 04 00 f5 00 00 00 00 db 2d 74 ff \
             1c 1d 00 14",
        ),
    ]);
}

#[test]
fn places_that_need_a_copy_or_another_form_are_refused() {
    for (declarations, statement) in [
        ("Dim i As Integer", "Rl i"),
        ("Dim a() As Integer", "Rl a(1)"),
        ("Dim s As String * 3", "Rs s"),
    ] {
        assert_eq!(
            compile(declarations, statement),
            Err(LowerErrorKind::UnsupportedNode),
            "{statement}"
        );
    }
}

/// An array parameter takes the address of the variable holding the array.
#[test]
fn a_dynamic_array_is_passed_as_the_address_of_its_variable() {
    check(&[
        ("Dim a() As Long", "Ra a", "04 78 ff 0a 00 00 04 00 14"),
        ("", "Ra ma", "07 08 00 18 00 0a 00 00 04 00 14"),
        ("", "Ra pa", "6c 14 00 0a 00 00 04 00 14"),
        ("Dim a() As Long", "R2a a, a", "04 78 ff 04 78 ff 0a 00 00 08 00 14"),
    ]);
}

/// A fixed array is held in place: its address goes into a temporary, and the
/// temporary's address is passed. Each argument takes a temporary of its own.
#[test]
fn a_fixed_array_is_passed_through_a_temporary() {
    check(&[
        ("Dim a(3) As Long", "Ra a", "04 64 ff 59 5c ff 0a 00 00 04 00 14"),
        ("", "Ra mf", "07 08 00 20 00 59 78 ff 0a 00 00 04 00 14"),
        ("Dim a(3) As Long, b(1 To 2, 1 To 2) As Long", "R2a a, b", "04 40 ff 59 34 ff 04 64 ff 59 38 ff 0a 00 00 08 00 14"),
        ("Dim a(3) As Long", "R2a a, a", "04 64 ff 59 58 ff 04 64 ff 59 5c ff 0a 00 00 08 00 14"),
        ("Dim a(3) As Long", "Ra a: Ra a", "04 64 ff 59 5c ff 0a 00 00 04 00 04 64 ff 59 5c ff 0a 00 00 04 00 14"),
        ("Dim a(3) As Long, b() As Long", "R2a b, a", "04 64 ff 59 58 ff 04 5c ff 0a 00 00 08 00 14"),
    ]);
}

#[test]
fn arrays_of_each_element_type_are_passed() {
    check(&[
        ("Dim a() As String", "Sa a", "04 78 ff 0a 00 00 04 00 14"),
        ("Dim a(3) As String", "Sa a", "04 64 ff 59 5c ff 0a 00 00 04 00 14"),
    ]);
}

/// Empty brackets after the name of an array change nothing: the whole array is
/// passed.
#[test]
fn empty_brackets_after_an_array_name_pass_the_whole_array() {
    check(&[
        ("Dim a() As Long", "Ra a()", "04 78 ff 0a 00 00 04 00 14"),
        ("Dim a(3) As Long", "Ra a()", "04 64 ff 59 5c ff 0a 00 00 04 00 14"),
        ("", "Ra ma()", "07 08 00 18 00 0a 00 00 04 00 14"),
        ("", "Ra mf()", "07 08 00 20 00 59 78 ff 0a 00 00 04 00 14"),
        ("", "Ra pa()", "6c 14 00 0a 00 00 04 00 14"),
        ("Dim a() As Long", "Call R2a(a(), a)", "04 78 ff 04 78 ff 0a 00 00 08 00 14"),
        ("Dim a() As String", "Sa a()", "04 78 ff 0a 00 00 04 00 14"),
    ]);
}

#[test]
fn empty_brackets_are_refused_where_the_name_alone_is() {
    for (declarations, statement) in [
        // A bracketed array, a value parameter's place and a `Variant`.
        ("Dim a() As Long", "Ra (a())"),
        ("Dim a() As Long", "Rl a()"),
        ("Dim v As Variant", "Ra v()"),
        ("Dim a() As Long, n As Long", "n = a()"),
        ("Dim a() As Long, v As Variant", "v = a()"),
    ] {
        assert!(compile(declarations, statement).is_err(), "{declarations}: {statement}");
    }
}

#[test]
fn some_whole_arrays_are_refused() {
    // A `Static` array has no place in a procedure's static block yet.
    for declarations in ["Static a() As Long", "Static a(3) As Long"] {
        assert_eq!(
            compile(declarations, "Ra a"),
            Err(LowerErrorKind::UnsupportedType),
            "{declarations}"
        );
    }
    // Another element type, a bracketed array and elements named by their
    // module.
    for (declarations, statement, error) in [
        ("Dim a() As Integer", "Ra a", LowerErrorKind::UnsupportedNode),
        ("Dim a(3) As String * 2", "Sa a", LowerErrorKind::UnsupportedType),
        ("Dim a() As Long", "Ra (a)", LowerErrorKind::UnsupportedNode),
        ("Dim a() As Q", "Qa a", LowerErrorKind::UnsupportedType),
    ] {
        assert_eq!(compile(declarations, statement), Err(error), "{declarations}: {statement}");
    }
}

/// The code of a statement calling `c.M`, whose parameter of `ty` is `ByRef`.
fn method_call(
    types: &[VbaType],
    declarations: &str,
    statement: &str,
) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "Dim m As Long, ms As String\nSub S(p As Long)\nDim c As New Class1\n\
         {declarations}\n{statement}\nEnd Sub\n"
    );
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let params = types.iter().map(|ty| (ty.clone(), false)).collect();
    let method = ClassMemberSlot::Method { name: "M".to_string(), ret_type: None, params };
    let classes: HashMap<String, ExternalClass> =
        [("class1".to_string(), ExternalClass { members: vec![method] })].into();
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &classes);
    lower_module_with_classes(&module, &arena, 0x0008, &classes)
        .map(|mut lowered| lowered.procs.remove(0).code.to_vec())
        .map_err(|error| error.kind)
}

#[test]
fn a_method_writes_to_the_variable_or_element_passed() {
    for (ty, declarations, statement, expected) in [
        (VbaType::Long, "", "c.M m", "07 08 00 00 00 04 78 ff 24 00 00 0d 1c 00 01 00 14"),
        (VbaType::String, "", "c.M ms", "07 08 00 04 00 04 78 ff 24 00 00 0d 1c 00 01 00 14"),
        (VbaType::Long, "", "c.M p", "6c 0c 00 04 78 ff 24 00 00 0d 1c 00 01 00 14"),
        (
            VbaType::Long,
            "Dim a() As Long",
            "c.M a(1)",
            "f5 01 00 00 00 6c 74 ff 2e 70 ff 40 04 78 ff 24 00 00 0d 1c 00 01 00 2d 70 ff 14",
        ),
    ] {
        assert_eq!(
            method_call(std::slice::from_ref(&ty), declarations, statement),
            Ok(bytes(expected)),
            "{statement}"
        );
    }
}

/// Brackets written by the statement itself pass a copy to a method too.
#[test]
fn a_method_statement_in_brackets_passes_a_copy_of_an_element() {
    assert_eq!(
        method_call(&[VbaType::Long], "Dim a() As Long", "c.M(a(1))"),
        Ok(bytes(
            "f5 01 00 00 00 6c 74 ff 9e 59 70 ff 04 78 ff 24 00 00 0d 1c 00 01 00 14"
        ))
    );
}

/// A class member takes a fixed array through a temporary; a dynamic one is not
/// implemented.
#[test]
fn a_method_refuses_a_dynamic_array() {
    assert_eq!(
        method_call(
            &[VbaType::Array(Box::new(VbaType::Long))],
            "Dim a() As Long",
            "c.M a",
        ),
        Err(LowerErrorKind::UnsupportedNode)
    );
    assert_eq!(
        method_call(
            &[VbaType::Array(Box::new(VbaType::Long))],
            "Dim a() As Long",
            "c.M a()",
        ),
        Err(LowerErrorKind::UnsupportedNode)
    );
}

/// A method takes `a()` as it takes `a`.
#[test]
fn a_method_takes_a_fixed_array_named_with_empty_brackets() {
    let ty = [VbaType::Array(Box::new(VbaType::Long))];
    let alone = method_call(&ty, "Dim a(3) As Long", "c.M a");
    assert!(alone.is_ok());
    assert_eq!(method_call(&ty, "Dim a(3) As Long", "c.M a()"), alone);
}

/// An object passed from an `As New` variable is written back after the call;
/// with an array locked for the same statement this is not implemented.
#[test]
fn a_method_call_that_locks_an_array_and_writes_an_object_back_is_refused() {
    assert_eq!(
        method_call(
            &[VbaType::Long, VbaType::Object],
            "Dim a() As Long\nDim o As New Class1",
            "c.M a(1), o",
        ),
        Err(LowerErrorKind::UnsupportedNode)
    );
}
