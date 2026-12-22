use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_syntax::frontend::cond_compile::parse_cond_comp_args;

use super::method_count;

fn counted(source: &str, constants: &str) -> u32 {
    let mut context = ScannerContext::new(1, 1, 0x409);
    context.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut context, source.as_bytes());
    parser.set_conditional_constants(parse_cond_comp_args(constants).unwrap());
    let top = parser.parse_module(&mut arena);
    assert!(
        parser.diagnostics.items().is_empty(),
        "{:?}",
        parser.diagnostics.items()
    );
    drop(parser);
    method_count(&arena, &top)
}

#[test]
fn a_module_without_procedures_has_no_methods() {
    assert_eq!(counted("", ""), 0);
    let declarations =
        "Attribute VB_Name = \"M\"\nOption Explicit\nPublic a As Long\nPrivate Const b = 1\n\
                        Private Type T\n    x As Long\nEnd Type\nPublic Enum E\n    e1\nEnd Enum\n";
    assert_eq!(counted(declarations, ""), 0);
}

#[test]
fn subs_and_functions_count_whatever_their_visibility() {
    let source = "Sub A()\nEnd Sub\nPublic Sub B()\nEnd Sub\nPrivate Sub C()\nEnd Sub\n\
                  Static Sub E()\nEnd Sub\nFunction F() As Long\nEnd Function\n\
                  Private Function G(x As Long) As Long\nEnd Function\n";
    assert_eq!(counted(source, ""), 6);
}

#[test]
fn each_property_procedure_counts() {
    let source = "Public Property Get V() As Variant\nEnd Property\n\
                  Public Property Let V(x As Variant)\nEnd Property\n\
                  Public Property Set V(x As Variant)\nEnd Property\n";
    assert_eq!(counted(source, ""), 3);
}

#[test]
fn declare_statements_count() {
    let source = "Private Declare Sub Sleep Lib \"kernel32\" (ByVal ms As Long)\n\
                  Public Declare Function GetTickCount Lib \"kernel32\" () As Long\n\
                  Sub Main()\nEnd Sub\n";
    assert_eq!(counted(source, ""), 3);
}

#[test]
fn procedures_left_out_by_conditional_compilation_do_not_count() {
    let source = "#If EXTRA Then\nSub A()\nEnd Sub\n#End If\nSub B()\nEnd Sub\n";
    assert_eq!(counted(source, ""), 1);
    assert_eq!(counted(source, "EXTRA = 1"), 2);
}

#[test]
fn a_procedure_written_on_one_line_counts_once() {
    assert_eq!(
        counted("Sub A(): End Sub\nSub B()\n    A: A\nEnd Sub\n", ""),
        2
    );
}
