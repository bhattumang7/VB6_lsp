use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;

use super::is_public_class;

fn public(source: &str) -> bool {
    let mut context = ScannerContext::new(1, 1, 0x409);
    context.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut context, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.items().is_empty(), "{source}");
    drop(parser);
    is_public_class(&context, &arena, &top)
}

#[test]
fn a_class_is_public_when_its_last_exposed_attribute_says_so() {
    let cases = [
        ("", false),
        ("Attribute VB_Name = \"C\"\nAttribute VB_Creatable = True\n", false),
        ("Attribute VB_Exposed = False\n", false),
        ("Attribute VB_Exposed = True\n", true),
        ("attribute vb_exposed = true\n", true),
        ("Attribute VB_Exposed = -1\n", true),
        ("Attribute VB_Exposed = 0\n", false),
        ("Attribute VB_Exposed = True\nAttribute VB_Exposed = False\n", false),
        ("Attribute VB_Exposed = False\nAttribute VB_Exposed = True\n", true),
    ];
    for (source, expected) in cases {
        assert_eq!(public(source), expected, "{source:?}");
    }
}
