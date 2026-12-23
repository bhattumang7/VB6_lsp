//! The variables of a procedure declared `Static` keep their values between calls.

use vb6_sema::sema::{bind, BoundModule};
use vb6_syntax::frontend::ast::ExprArena;
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::ScannerContext;

const BODY: &str = "    Dim a As Long, b(3) As Long, c() As Long, d As New Collection
    If a Then
        Dim e As String * 5
    End If
    Static f As Long
    Const g = 1
    ReDim h(a)
";

/// Whether each local of the first procedure is static, with its name.
fn locals(src: &str) -> Vec<(String, bool)> {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::with_module_kind(&mut ctx, src.as_bytes(), ModuleKind::Class);
    let top = parser.parse_module(&mut arena);
    assert!(!parser.diagnostics.has_errors(), "{src}");
    let spans = std::mem::take(&mut parser.node_spans);
    let vis = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let module: BoundModule = bind(&ctx, &arena, &top, &spans, &vis);
    module.procs[0]
        .locals
        .iter()
        .map(|local| (ctx.symbol(local.sym_id as usize).name.to_ascii_lowercase(), local.is_static))
        .collect()
}

fn named(expected: &[(&str, bool)]) -> Vec<(String, bool)> {
    expected.iter().map(|(name, is_static)| (name.to_string(), *is_static)).collect()
}

#[test]
fn every_variable_of_a_static_procedure_is_static() {
    let all = named(&[
        ("a", true), ("b", true), ("c", true), ("d", true), ("e", true), ("f", true), ("g", false), ("h", true),
    ]);
    for header in ["Static Sub S()", "Private Static Sub S()", "Static Public Sub S()", "Friend Static Sub S()", "Sub S() Static"] {
        assert_eq!(locals(&format!("{header}\n{BODY}End Sub\n")), all, "{header}");
    }
}

#[test]
fn the_result_of_a_static_function_is_not_static() {
    assert_eq!(
        locals("Static Function F() As Long\n    Dim a As Long\nEnd Function\n"),
        named(&[("f", false), ("a", true)])
    );
    assert_eq!(
        locals("Static Property Get P() As Long\n    Dim a As Long\nEnd Property\n"),
        named(&[("p", false), ("a", true)])
    );
}

#[test]
fn only_static_variables_of_other_procedures_are_static() {
    assert_eq!(
        locals(&format!("Sub S()\n{BODY}End Sub\nStatic Sub T()\nEnd Sub\n")),
        named(&[
            ("a", false), ("b", false), ("c", false), ("d", false), ("e", false), ("f", true), ("g", false), ("h", false),
        ])
    );
}
