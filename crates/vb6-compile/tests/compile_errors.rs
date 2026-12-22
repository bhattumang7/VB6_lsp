//! The parts of a project that are refused, each with what it names.

mod common;

use common::*;
use vb6_compile::*;
use vb6_sema::sema::VbaType;

fn refused(source: &Source, adjust: impl FnOnce(&mut ModuleSource<'_>)) -> CompileError {
    let mut module = source.module();
    adjust(&mut module);
    compile(project(vec![module])).unwrap_err()
}

fn unsupported(error: CompileError) -> Unsupported {
    match error {
        CompileError::Unsupported(part) => part,
        other => panic!("{other:?}"),
    }
}

fn module() -> String {
    "Module1".to_owned()
}

#[test]
fn a_declare_statement() {
    let source = parse("Module1", "Declare Sub Beep Lib \"kernel32\" ()\n");
    assert_eq!(unsupported(refused(&source, |_| {})), Unsupported::Declare { module: module() });
}

#[test]
fn a_module_that_states_binary_comparison_compiles_like_one_that_does_not() {
    let stated = parse("Module1", "Option Compare Binary\nSub S()\nEnd Sub\n");
    let silent = parse("Module1", "Sub S()\nEnd Sub\n");
    let object = |source: &Source| compile(project(vec![source.module()])).unwrap();
    assert_eq!(object(&stated), object(&silent));
}

#[test]
fn a_procedure_with_temporaries() {
    let source = parse("Module1", "Sub S()\n    Dim i As Long\n    For i = 1 To 2\n    Next\nEnd Sub\n");
    let expected = Unsupported::Temporaries { module: module(), procedure: "S".to_owned() };
    assert_eq!(unsupported(refused(&source, |_| {})), expected);
}

#[test]
fn a_long_fixed_length_string() {
    for text in ["Dim t As String * 65\n", "Sub S()\n    Dim t As String * 65\nEnd Sub\n"] {
        let source = parse("Module1", text);
        let expected = Unsupported::VariableType { module: module(), vba_type: VbaType::String };
        assert_eq!(unsupported(refused(&source, |_| {})), expected);
    }
}

#[test]
fn a_static_local() {
    let source = parse("Module1", "Sub S()\n    Static n As Long\nEnd Sub\n");
    assert_eq!(unsupported(refused(&source, |_| {})), Unsupported::Static { module: module() });
}

#[test]
fn a_name_outside_the_code_page() {
    let source = parse("\u{4E00}", "");
    let expected = Unsupported::Name { name: "\u{4E00}".to_owned() };
    assert_eq!(unsupported(refused(&source, |_| {})), expected);
}

#[test]
fn a_call_into_another_module() {
    let source = parse("Module1", "Sub S()\n    Elsewhere\nEnd Sub\n");
    match refused(&source, |_| {}) {
        CompileError::Lower { module, .. } => assert_eq!(module, "Module1"),
        other => panic!("{other:?}"),
    }
}

#[test]
fn a_frame_past_its_limit() {
    let source = parse(
        "Module1",
        "Sub S()\n    Dim t As String * 20000\n    Dim u As String * 20000\nEnd Sub\n",
    );
    let expected = source.bound().diagnostics.items().to_vec();
    assert_eq!(expected.len(), 1);
    match refused(&source, |_| {}) {
        CompileError::Binding { module, diagnostics } => {
            assert_eq!(module, "Module1");
            assert_eq!(diagnostics, expected);
        }
        other => panic!("{other:?}"),
    }
}
