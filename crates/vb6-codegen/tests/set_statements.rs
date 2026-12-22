//! `Set` statements and `Is Nothing` for every kind of object variable.
//!
//! Frame offsets: a 4-byte first local is at -136 (`78 ff`), the next at -140
//! (`74 ff`). Parameters start at +12 and module variables at offset 0 of
//! module descriptor 0x0008. A borrowed reference is stored taking a reference
//! of its own; a new, converted or returned one is moved in.

use std::collections::HashMap;

use vb6_codegen::{lower_module_with_classes, LowerErrorKind};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind_with_classes, ExternalClass};

/// The code of the module's first procedure.
fn compile(source: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let classes: HashMap<String, ExternalClass> = ["class1", "class2"]
        .into_iter()
        .map(|name| (name.to_string(), ExternalClass { members: Vec::new() }))
        .collect();
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &classes);
    lower_module_with_classes(&module, &arena, 0x0008, &classes)
        .map_err(|error| error.kind)
        .map(|mut lowered| lowered.procs.remove(0).code)
}

fn hex(text: &str) -> Vec<u8> {
    text.split_whitespace().map(|b| u8::from_str_radix(b, 16).unwrap()).collect()
}

#[track_caller]
fn check(source: &str, expected: &str) {
    assert_eq!(compile(source), Ok(hex(expected)), "{source}");
}

/// `Sub S()` with `statements`.
#[track_caller]
fn check_body(statements: &str, expected: &str) {
    check(&format!("Sub S()\n{statements}\nEnd Sub\n"), expected);
}

#[test]
fn an_object_local_as_target() {
    check_body("Dim a As Object\nSet a = Nothing", "fc 63 fc f8 78 ff 14");
    check_body("Dim a As Object\nDim b As Object\nSet a = b", "6c 74 ff fc f8 78 ff 14");
    check_body("Dim a As Object\nSet a = New Class1", "fd f4 00 00 19 78 ff 14");
    // A class reference is an `Object` without conversion.
    check_body("Dim a As Object\nDim c As Class1\nSet a = c", "6c 74 ff fc f8 78 ff 14");
}

#[test]
fn a_class_local_as_target() {
    check_body("Dim c As Class1\nSet c = Nothing", "fc 63 3d 00 00 19 78 ff 14");
    check_body("Dim c As Class1\nDim d As Class1\nSet c = d", "6c 74 ff fc f8 78 ff 14");
    check_body("Dim c As Class1\nDim o As Object\nSet c = o", "6c 74 ff 3d 00 00 19 78 ff 14");
    check_body("Dim c As Class1\nDim d As Class2\nSet c = d", "6c 74 ff 3d 00 00 19 78 ff 14");
}

#[test]
fn an_as_new_source_is_created_on_first_use() {
    check_body(
        "Dim a As Object\nDim b As New Class1\nSet a = b",
        "04 74 ff 56 00 00 fc f8 78 ff 14",
    );
    check_body(
        "Dim c As Class2\nDim b As New Class1\nSet c = b",
        "04 74 ff 56 00 00 3d 01 00 19 78 ff 14",
    );
}

#[test]
fn a_parameter_as_target_and_source() {
    check("Sub S(a As Object)\nSet a = Nothing\nEnd Sub\n", "fc 63 fd 28 0c 00 14");
    check("Sub S(a As Object)\nSet a = New Class1\nEnd Sub\n", "fd f4 00 00 fd 2f 0c 00 14");
    check("Sub S(ByVal a As Object)\nSet a = Nothing\nEnd Sub\n", "fc 63 fc f8 0c 00 14");
    check("Sub S(c As Class1)\nSet c = Nothing\nEnd Sub\n", "fc 63 3d 00 00 fd 2f 0c 00 14");
    check(
        "Sub S(a As Object, ByVal c As Class1)\nDim o As Object\nSet o = a\nSet o = c\nEnd Sub\n",
        "80 0c 00 fc f8 78 ff 6c 10 00 fc f8 78 ff 14",
    );
}

#[test]
fn a_module_variable_as_target_and_source() {
    let module = |body: &str| format!("Dim m As Object\nDim c As Class1\nSub S()\n{body}\nEnd Sub\n");
    check(&module("Set m = Nothing"), "fc 63 fd e8 08 00 00 00 14");
    check(&module("Set m = New Class1"), "fd f4 00 00 fd ef 08 00 00 00 14");
    check(&module("Set m = c"), "94 08 00 04 00 fd e8 08 00 00 00 14");
    check(&module("Set c = m"), "94 08 00 00 00 3d 00 00 fd ef 08 00 04 00 14");
    check(&module("Dim o As Object\nSet o = m"), "94 08 00 00 00 fc f8 78 ff 14");
}

#[test]
fn a_static_local_as_target_and_source() {
    check_body("Static a As Object\nSet a = Nothing", "fc 63 5f 08 00 04 00 fd 88 00 00 14");
    check_body(
        "Static a As Object\nSet a = New Class1",
        "fd f4 00 00 5f 08 00 04 00 fd 8f 00 00 14",
    );
    check_body(
        "Static a As Object\nDim o As Object\nSet o = a",
        "5f 08 00 04 00 8a 00 00 fc f8 78 ff 14",
    );
}

#[test]
fn a_returned_object_is_moved_in() {
    for source in ["F", "F()"] {
        check(
            &format!(
                "Sub S()\nDim o As Object\nSet o = {source}\nEnd Sub\n\
                 Function F() As Object\nEnd Function\n"
            ),
            "0b 00 00 00 00 19 78 ff 14",
        );
    }
    check("Function F() As Object\nSet F = Nothing\nEnd Function\n", "fc 63 fc f8 78 ff 14");
}

#[test]
fn is_nothing_for_every_kind_of_variable() {
    check(
        "Dim m As Object\nSub S()\nDim r As Boolean\nr = m Is Nothing\nEnd Sub\n",
        "94 08 00 00 00 fc 63 fb d2 70 7a ff 14",
    );
    check(
        "Sub S(a As Object)\nDim r As Boolean\nr = a Is Nothing\nEnd Sub\n",
        "80 0c 00 fc 63 fb d2 70 7a ff 14",
    );
    check(
        "Sub S(ByVal c As Class1)\nDim r As Boolean\nr = c Is Nothing\nEnd Sub\n",
        "6c 0c 00 fc 63 fb d2 70 7a ff 14",
    );
    check_body(
        "Dim c As Class1\nDim r As Boolean\nr = c Is Nothing",
        "6c 78 ff fc 63 fb d2 70 76 ff 14",
    );
}

#[test]
fn a_conversion_that_needs_a_temporary_is_refused() {
    for source in [
        "Sub S()\nDim c As Class1\nSet c = New Class2\nEnd Sub\n",
        "Sub S()\nDim c As Class1\nSet c = F\nEnd Sub\nFunction F() As Object\nEnd Function\n",
    ] {
        assert_eq!(compile(source), Err(LowerErrorKind::UnsupportedType), "{source}");
    }
}
