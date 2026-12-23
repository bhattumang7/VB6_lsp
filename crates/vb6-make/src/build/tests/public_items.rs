use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;

use super::{class_help, is_creatable_class, is_public_class, ClassHelp};

/// Whether the source says public, and whether it says creatable.
fn flags(source: &str) -> (bool, bool) {
    let mut context = ScannerContext::new(1, 1, 0x409);
    context.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut context, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.items().is_empty(), "{source}");
    drop(parser);
    (
        is_public_class(&context, &arena, &top),
        is_creatable_class(&context, &arena, &top),
    )
}

fn public(source: &str) -> bool {
    flags(source).0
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

#[test]
fn a_class_is_creatable_when_its_last_creatable_attribute_says_so() {
    let cases = [
        ("", false),
        ("Attribute VB_Exposed = True\n", false),
        ("Attribute VB_Creatable = True\n", true),
        ("Attribute VB_Creatable = False\n", false),
        ("Attribute VB_Creatable = True\nAttribute VB_Creatable = False\n", false),
        ("Attribute VB_Creatable = False\nAttribute VB_Creatable = -1\n", true),
    ];
    for (source, expected) in cases {
        assert_eq!(flags(source).1, expected, "{source:?}");
    }
}

/// The description and help identifier the source gives a class.
fn help(source: &str) -> (Option<String>, u32) {
    let mut context = ScannerContext::new(1, 1, 0x409);
    context.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut context, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.items().is_empty(), "{source}");
    drop(parser);
    let ClassHelp { description, help_context } = class_help(&context, &arena, &top);
    (description, help_context)
}

#[test]
fn the_last_documentation_attributes_decide() {
    let text = |text: &str| Some(text.to_owned());
    let cases = [
        ("", None, 0),
        ("Attribute VB_Description = \"About\"\n", text("About"), 0),
        ("attribute vb_description = \"About\"\nAttribute vb_helpid = 7\n", text("About"), 7),
        ("Attribute VB_HelpID = 100000\n", None, 100_000),
        ("Attribute VB_HelpID = -1\n", None, u32::MAX),
        ("Attribute VB_HelpID = 3\nAttribute VB_HelpID = 0\n", None, 0),
        ("Attribute VB_Description = \"a\"\nAttribute VB_Description = \"b\"\n", text("b"), 0),
        ("Attribute VB_Description = \"a\"\nAttribute VB_Description = \"\"\n", None, 0),
        ("Attribute VB_Description = \"say \"\"hi\"\"\"\n", text("say \"hi\""), 0),
    ];
    for (source, description, context) in cases {
        assert_eq!(help(source), (description, context), "{source:?}");
    }
}

#[test]
fn a_backslash_in_a_description_escapes_a_line_break_or_itself() {
    let cases = [
        (r"a\nb", "a\nb"),
        (r"a\rb", "a\rb"),
        (r"a\\b", r"a\b"),
        (r"a\\nb", r"a\nb"),
        (r"a\tb", "atb"),
        (r"a\Nb", "aNb"),
        (r"end\", "end"),
    ];
    for (written, expected) in cases {
        let source = format!("Attribute VB_Description = \"{written}\"\n");
        assert_eq!(help(&source).0.as_deref(), Some(expected), "{written}");
    }
    assert_eq!(help("Attribute VB_Description = \"\\\"\n").0, None);
}
