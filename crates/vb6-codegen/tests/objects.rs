//! `Is` and `TypeOf ... Is`, from source to the whole procedure's p-code.
//!
//! Frame offsets: a 4-byte first local is at -136 (`78 ff`), the next at -140
//! (`74 ff`), then -144 (`70 ff`); a Variant takes 16 bytes. Parameters start
//! at +12 and module variables at offset 0 of module descriptor 0x0008.

use std::collections::HashMap;

use vb6_codegen::{lower_module_with_classes, LowerErrorKind};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind_with_classes, AccessorKind, ClassMemberSlot, ExternalClass, VbaType};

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
    lower_module_with_classes(&module, &arena, 0x0008, &classes).map(|mut lowered| lowered.procs.remove(0).code)
        .map_err(|error| error.kind)
}

fn hex(text: &str) -> Vec<u8> {
    text.split_whitespace().map(|b| u8::from_str_radix(b, 16).unwrap()).collect()
}

#[track_caller]
fn check(statements: &str, expected: &str) {
    let source = format!("Sub S()\n{statements}\nEnd Sub\n");
    assert_eq!(compile(&source), Ok(hex(expected)), "{source}");
}

#[track_caller]
fn check_module(source: &str, expected: &str) {
    assert_eq!(compile(source), Ok(hex(expected)), "{source}");
}

#[track_caller]
fn rejects(statements: &str, error: LowerErrorKind) {
    let source = format!("Sub S()\n{statements}\nEnd Sub\n");
    assert_eq!(compile(&source), Err(error), "{source}");
}

#[test]
fn is_between_object_variables() {
    check(
        "Dim a As Object\nDim b As Object\nDim r As Boolean\nr = a Is b",
        // a at -136, b at -140, r at -142
        "6c 78 ff 6c 74 ff fb d2 70 72 ff 14",
    );
}

#[test]
fn is_nothing_on_either_side_and_negated() {
    check(
        "Dim a As Object\nDim r As Boolean\nr = a Is Nothing",
        "6c 78 ff fc 63 fb d2 70 76 ff 14",
    );
    check(
        "Dim a As Object\nDim r As Boolean\nr = Nothing Is a",
        "fc 63 6c 78 ff fb d2 70 76 ff 14",
    );
}

#[test]
fn is_as_a_condition() {
    check(
        "Dim a As Object\nDim n As Long\nIf a Is Nothing Then\nn = 1\nEnd If",
        // branch-false past the assignment
        "6c 78 ff fc 63 fb d2 1c 12 00 f5 01 00 00 00 71 74 ff 14",
    );
}

#[test]
fn is_on_class_variables() {
    check(
        "Dim a As Class1\nDim r As Boolean\nr = a Is Nothing",
        "6c 78 ff fc 63 fb d2 70 76 ff 14",
    );
    // `As New` creates the instance before the test; entry 0 is the class.
    check(
        "Dim a As New Class1\nDim b As New Class1\nDim r As Boolean\nr = a Is b",
        "04 78 ff 56 00 00 04 74 ff 56 00 00 fb d2 70 72 ff 14",
    );
}

#[test]
fn is_on_parameters_and_module_variables() {
    check_module(
        "Sub S(ByVal a As Object, b As Object)\nDim r As Boolean\nr = a Is b\nEnd Sub\n",
        "6c 0c 00 80 10 00 fb d2 70 7a ff 14",
    );
    check_module(
        "Dim g As Object\nSub S()\nDim r As Boolean\nr = g Is Nothing\nEnd Sub\n",
        "94 08 00 00 00 fc 63 fb d2 70 7a ff 14",
    );
}

#[test]
fn is_converts_a_variant_to_its_unknown_pointer() {
    check(
        "Dim v As Variant\nDim a As Object\nDim r As Boolean\nr = v Is a",
        // the Variant occupies -148..-132, so a is at -152 and r at -154
        "04 6c ff fc 71 6c 68 ff fb d2 70 66 ff 14",
    );
}

#[test]
fn type_of_object_and_variant() {
    check(
        "Dim a As Object\nDim r As Boolean\nr = TypeOf a Is Class1",
        "6c 78 ff fe 8d 00 00 70 76 ff 14",
    );
    check(
        "Dim v As Variant\nDim r As Boolean\nr = TypeOf v Is Class1",
        "04 6c ff fc 6f 00 00 70 6a ff 14",
    );
}

#[test]
fn type_of_shares_one_entry_per_type() {
    check(
        "Dim a As Object\nDim r As Boolean\nr = TypeOf a Is Class1\nr = TypeOf a Is Class2\n\
         r = TypeOf a Is Object\nr = TypeOf a Is Class1",
        "6c 78 ff fe 8d 00 00 70 76 ff 6c 78 ff fe 8d 01 00 70 76 ff \
         6c 78 ff fe 8d 02 00 70 76 ff 6c 78 ff fe 8d 00 00 70 76 ff 14",
    );
}

#[test]
fn type_entry_follows_the_operands_entries() {
    // entry 0 creates the instance, entry 1 is the tested interface
    check(
        "Dim a As New Class1\nDim r As Boolean\nr = TypeOf a Is Class1",
        "04 78 ff 56 00 00 fe 8d 01 00 70 76 ff 14",
    );
}

#[test]
fn a_cast_and_a_type_test_share_the_interface_entry() {
    check(
        "Dim a As Class1\nDim r As Boolean\nSet a = Nothing\nr = TypeOf a Is Class1",
        "fc 63 3d 00 00 19 78 ff 6c 78 ff fe 8d 00 00 70 76 ff 14",
    );
}

#[test]
fn operands_without_a_lowering() {
    // a function result is an owned reference held in a temporary
    let source = "Sub S()\nDim r As Boolean\nr = F() Is Nothing\nEnd Sub\n\
                  Function F() As Object\nEnd Function\n";
    assert_eq!(compile(source), Err(LowerErrorKind::UnsupportedNode));
    rejects("Dim a(3) As Object\nDim r As Boolean\nr = a(1) Is Nothing", LowerErrorKind::UnsupportedNode);
    rejects("Dim a As Object\nDim r As Boolean\nr = (a) Is Nothing", LowerErrorKind::UnsupportedNode);
    rejects("Static v As Variant\nDim r As Boolean\nr = v Is Nothing", LowerErrorKind::UnsupportedNode);
    rejects("Dim n As Long\nDim r As Boolean\nr = n Is Nothing", LowerErrorKind::UnsupportedType);
}

#[test]
fn operands_and_types_that_are_rejected() {
    rejects("Static a As Class1\nDim r As Boolean\nr = a Is Nothing", LowerErrorKind::UnsupportedType);
    rejects(
        "Dim a As Object\nDim r As Boolean\nr = TypeOf a Is Lib.Class1",
        LowerErrorKind::UnsupportedNode,
    );
    let source = "Type T\nx As Long\nEnd Type\n\
                  Sub S()\nDim a As Object\nDim r As Boolean\nr = TypeOf a Is T\nEnd Sub\n";
    assert_eq!(compile(source), Err(LowerErrorKind::UnsupportedType));
}

#[test]
fn a_static_object_is_loaded_from_the_static_block() {
    check(
        "Static a As Object\nDim r As Boolean\nr = a Is Nothing",
        "5f 08 00 04 00 8a 00 00 fc 63 fb d2 70 7a ff 14",
    );
}

#[test]
fn not_applies_to_the_result() {
    check(
        "Dim a As Object\nDim r As Boolean\nr = Not a Is Nothing",
        "6c 78 ff fc 63 fb d2 c3 70 76 ff 14",
    );
}

/// Code of a statement over an object of a class with a `Single` public field
/// `F` and a `Single` property `P`.
fn class_single_code(statement: &str) -> Vec<u8> {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let source = format!("Sub S()\nDim o As New Class1\nDim s As Single\n{statement}\nEnd Sub\n");
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let members = vec![
        ClassMemberSlot::Field { name: "f".into(), vba_type: VbaType::Single, is_object: false },
        ClassMemberSlot::PropertyAccessor { name: "p".into(), vba_type: VbaType::Single, kind: AccessorKind::Get },
    ];
    let classes: HashMap<String, ExternalClass> =
        [("class1".to_string(), ExternalClass { members })].into_iter().collect();
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &classes);
    lower_module_with_classes(&module, &arena, 0x0008, &classes).expect("lowers").procs.remove(0).code
}

#[test]
fn a_property_is_computed_and_a_public_variable_is_not() {
    let call = |slot: &str, rest: &str| hex(&format!("04 70 ff 04 78 ff 24 00 00 0d {slot} 00 01 00 {rest}"));
    assert_eq!(class_single_code("s = CSng(o.F)"), call("1c", "6e 70 ff 73 74 ff 14"));
    // `ea` rounds what the property returned.
    assert_eq!(class_single_code("s = CSng(o.P)"), call("24", "6e 70 ff ea 73 74 ff 14"));
}
