//! `Set` into an own property: values that are not implemented.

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

fn bytes(text: &str) -> Vec<u8> {
    text.split_whitespace().map(|b| u8::from_str_radix(b, 16).expect("hex")).collect()
}

/// An object passed by value is held in a temporary of its own, released after
/// the call.
#[test]
fn an_object_variable_set_to_a_property_is_held_in_a_temporary() {
    let by_value = "Property Set P(ByVal v As Object)\nEnd Property\n";
    let source = format!("Sub S()\nDim o As Object\nSet P = o\nEnd Sub\n{by_value}");
    assert_eq!(compile(&source), Ok(bytes("6c 78 ff fd 9c 74 ff 0a 00 00 04 00 1a 74 ff 14")));
}

#[test]
fn a_value_not_implemented_for_a_property_is_refused() {
    let by_value = "Property Set P(ByVal v As Object)\nEnd Property\n";
    let by_reference = "Property Set P(v As Object)\nEnd Property\n";
    let variant = "Property Set P(ByVal v As Variant)\nEnd Property\n";
    use LowerErrorKind::{UnsupportedNode, UnsupportedType};
    for (body, property, refusal) in [
        ("Dim c As Class1\nSet P = c", by_value, UnsupportedNode),
        ("Dim c As New Class1\nSet P = c", by_value, UnsupportedNode),
        ("Static c As Class1\nSet P = c", by_value, UnsupportedType),
        ("Set P = Nothing", by_value, UnsupportedNode),
        ("Dim c As Class1\nSet P = c", by_reference, UnsupportedNode),
        ("Dim c As Class1\nSet P = c", variant, UnsupportedNode),
    ] {
        let source = format!("Sub S()\n{body}\nEnd Sub\n{property}");
        assert_eq!(compile(&source), Err(refusal), "{source}");
    }
}
