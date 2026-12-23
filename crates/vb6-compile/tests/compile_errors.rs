//! The parts of a project that are refused, each with what it names.

mod common;

use common::*;
use vb6_compile::*;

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
fn a_module_that_states_binary_comparison_compiles_like_one_that_does_not() {
    let stated = parse("Module1", "Option Compare Binary\nSub S()\nEnd Sub\n");
    let silent = parse("Module1", "Sub S()\nEnd Sub\n");
    let object = |source: &Source| compile(project(vec![source.module()])).unwrap();
    assert_eq!(object(&stated), object(&silent));
}

#[test]
fn a_long_fixed_length_string() {
    for text in ["Dim t As String * 65\n", "Sub S()\n    Dim t As String * 65\nEnd Sub\n"] {
        let source = parse("Module1", text);
        match refused(&source, |_| {}) {
            CompileError::Lower { module: name, error } => assert_eq!(
                (name, format!("{:?}", error.kind)),
                (module(), "UnsupportedType".to_owned())
            ),
            other => panic!("{other:?}"),
        }
    }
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
    // Each takes 16 bytes, and 2039 of them fit.
    let locals: String = (0..2040).map(|i| format!("    Dim v{i} As Variant\n")).collect();
    let source = parse("Module1", &format!("Sub S()\n{locals}End Sub\n"));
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
