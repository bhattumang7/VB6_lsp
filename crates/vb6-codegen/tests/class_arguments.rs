//! A plain variable passed `ByVal` to a class method.

use std::collections::HashMap;

use vb6_codegen::lower_module_with_classes;
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind_with_classes, ClassMemberSlot, ExternalClass, VbaType};

/// The code of a procedure that calls `c.M` with a variable of `ty`, `M`
/// taking it `ByVal`.
fn call_with(ty: VbaType, type_name: &str) -> Vec<u8> {
    let source = format!(
        "Sub S()\nDim c As New Class1\nDim v As {type_name}\nc.M v\nEnd Sub\n"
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
    let method = ClassMemberSlot::Method {
        name: "M".to_string(),
        ret_type: VbaType::Variant,
        params: vec![(ty, true)],
    };
    let classes: HashMap<String, ExternalClass> =
        [("class1".to_string(), ExternalClass { members: vec![method] })].into();
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &classes);
    let mut lowered =
        lower_module_with_classes(&module, &arena, 0x0008, &classes).expect("lowers");
    lowered.procs.remove(0).code
}

fn bytes(text: &str) -> Vec<u8> {
    text.split_whitespace().map(|b| u8::from_str_radix(b, 16).unwrap()).collect()
}

#[test]
fn integer_value_is_loaded_by_its_size() {
    assert_eq!(call_with(VbaType::Integer, "Integer"), bytes("6b 76 ff 04 78 ff 24 00 00 0d 1c 00 01 00 14"));
}

#[test]
fn object_value_is_staged() {
    assert_eq!(
        call_with(VbaType::Object, "Object"),
        bytes("6c 74 ff fd 9c 70 ff 04 78 ff 24 00 00 0d 1c 00 01 00 14")
    );
}
