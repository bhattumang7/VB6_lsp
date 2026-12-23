//! `Variant` variables used where a value of another type is taken.
//!
//! The variable's address is pushed and the conversion reads through it: `04`
//! for a local or a value parameter, `6c` for a reference parameter.

use vb6_codegen::{lower_module, LowerErrorKind};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::bind;

/// The p-code of the first procedure of the module.
fn compile(source: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(
        parser.diagnostics.is_empty(),
        "source has diagnostics: {source}"
    );
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let module = bind(&ctx, &arena, &top, &spans, &visibility);
    lower_module(&module, &arena, 0x0008)
        .map(|mut lowered| lowered.procs.remove(0).code)
        .map_err(|error| error.kind)
}

fn hex(text: &str) -> Vec<u8> {
    text.split_whitespace()
        .map(|b| u8::from_str_radix(b, 16).unwrap())
        .collect()
}

#[track_caller]
fn check(source: &str, expected: &str) {
    assert_eq!(compile(source), Ok(hex(expected)), "{source}");
}
#[test]
fn conversion_functions() {
    check(
        "Sub S()\nDim v As Variant\nDim x As Byte\nx = CByte(v)\nEnd Sub\n",
        "04 6c ff fc 44 fc f0 6a ff 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim x As Integer\nx = CInt(v)\nEnd Sub\n",
        "04 6c ff fc 45 70 6a ff 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim x As Long\nx = CLng(v)\nEnd Sub\n",
        "04 6c ff fc 46 71 68 ff 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim x As Single\nx = CSng(v)\nEnd Sub\n",
        "04 6c ff fc 42 73 68 ff 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim x As Double\nx = CDbl(v)\nEnd Sub\n",
        "04 6c ff fc 48 74 64 ff 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim x As Currency\nx = CCur(v)\nEnd Sub\n",
        "04 6c ff fc 49 72 64 ff 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim x As Date\nx = CDate(v)\nEnd Sub\n",
        "04 6c ff fc 4e 74 64 ff 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim x As Boolean\nx = CBool(v)\nEnd Sub\n",
        "04 6c ff fc 4d 70 6a ff 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim x As String\nx = CStr(v)\nEnd Sub\n",
        "04 6c ff fc 4b 31 68 ff 14",
    );
}

#[test]
fn every_place_of_a_variable() {
    check(
        "Sub S(v As Variant)\nDim n As Long\nn = CLng(v)\nEnd Sub\n",
        "6c 0c 00 fc 46 71 78 ff 14",
    );
    check(
        "Sub S(ByVal v As Variant)\nDim n As Long\nn = CLng(v)\nEnd Sub\n",
        "04 0c 00 fc 46 71 78 ff 14",
    );
    check(
        "Sub S()\nStatic v As Variant\nDim n As Long\nn = CLng(v)\nEnd Sub\n",
        "5f 08 00 04 00 06 00 00 fc 46 71 78 ff 14",
    );
    check(
        "Dim v As Variant\nSub S()\nDim n As Long\nn = CLng(v)\nEnd Sub\n",
        "07 08 00 00 00 fc 46 71 78 ff 14",
    );
}

#[test]
fn indexes_and_case_values() {
    check(
        "Sub S()\nDim v As Variant\nDim a(3) As Long\nDim n As Long\nn = a(v)\nEnd Sub\n",
        "04 6c ff fc 22 04 54 ff 9e 71 4c ff 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim a(3) As Long\nDim n As Long\na(v) = n\nEnd Sub\n",
        "6c 4c ff 04 6c ff fc 22 04 54 ff a3 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim a(3) As Long\nDim n As Long\na(1) = v\nEnd Sub\n",
        "04 6c ff fc 22 f5 01 00 00 00 04 54 ff a3 14",
    );
    check(
        "Sub S()\nStatic v As Variant\nDim a(3) As Long\na(1) = v\nEnd Sub\n",
        "5f 08 00 04 00 06 00 00 fc 22 f5 01 00 00 00 04 64 ff a3 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim a(3) As Long\nDim n As Long\nSelect Case n\nCase v\nn = 1\nEnd Select\nEnd Sub\n",
        "6c 4c ff 71 48 ff 6c 48 ff 04 6c ff fc 22 c7 1c 1a 00 f5 01 00 00 00 71 4c ff 14",
    );
}

#[test]
fn by_value_arguments() {
    check(
        "Sub S()\nDim v As Variant\nP v\nEnd Sub\nSub P(ByVal x As Long)\nEnd Sub\n",
        "04 6c ff fc 22 0a 00 00 04 00 14",
    );
    check(
        "Sub S()\nDim v As Variant\nP v, v, v\nEnd Sub\nSub P(ByVal x As Single, ByVal y As Byte, ByVal z As Currency)\nEnd Sub\n",
        "04 6c ff fc 0a 04 6c ff fc 12 04 6c ff fc 2a 37 0a 00 00 10 00 14",
    );
}

#[test]
fn statement_numbers() {
    check(
        "Sub S()\nDim v As Variant\nClose v\nEnd Sub\n",
        "04 6c ff 55 fd 3d 14",
    );
    check(
        "Sub S()\nDim v As Variant\nSeek #1, v\nEnd Sub\n",
        "f4 01 04 6c ff fc 22 fb fa 14",
    );
    check(
        "Sub S()\nDim v As Variant\nLock #1, v\nEnd Sub\n",
        "f4 01 04 6c ff fc 22 f5 00 00 00 00 fe 5e 04 00 14",
    );
    check(
        "Sub S()\nDim v As Variant\nWrite #v, 1\nEnd Sub\n",
        "f4 01 04 6c ff 55 ff 0f 00 00 0c 00 14",
    );
    check(
        "Sub S()\nDim v As Variant\nPrint #1, Spc(v)\nEnd Sub\n",
        "04 6c ff 55 f4 01 ff 0e 00 00 0c 00 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim d() As Long\nReDim d(v)\nEnd Sub\n",
        "f5 00 00 00 00 04 6c ff fc 22 04 68 ff fe 8e 01 00 03 00 04 00 80 00 14",
    );
    check(
        "Sub S()\nDim v As Variant\nError v\nEnd Sub\n",
        "04 6c ff fc 22 45 14",
    );
    check(
        "Sub S()\nDim v As Variant\nOn v GoTo 10\n10\nEnd Sub\n",
        "00 02 00 0c 04 6c ff 55 fe 96 02 00 0e 00 00 00 14",
    );
    check(
        "Sub S()\nDim v As Variant\nDim n As Long\nFor n = v To v Step v\nNext\nEnd Sub\n",
        "04 6c ff fc 22 04 68 ff 04 6c ff fc 22 04 6c ff fc 22 fe 6c 60 ff 20 00 04 68 ff 67 60 ff 18 00 14",
    );
}

#[test]
fn a_whole_array_of_variants_is_not_a_value() {
    let source = "Sub S()\nDim v(3) As Variant\nDim n As Long\nn = CLng(v)\nEnd Sub\n";
    assert_eq!(compile(source), Err(LowerErrorKind::UnsupportedType));
}

/// A `Static` string is stored by copying, so only a string that something
/// else holds can be assigned to it.
#[test]
fn a_static_string_takes_held_strings_only() {
    let source = |value: &str| {
        format!("Sub S()\nDim s As String\nDim n As Long\nDim w As Variant\nStatic x As String\nx = {value}\nEnd Sub\n")
    };
    check(&source("s"), "6c 78 ff 5f 08 00 04 00 fd 91 00 00 14");
    check(&source("CStr(s)"), "6c 78 ff 5f 08 00 04 00 fd 91 00 00 14");
    for value in ["n", "w", "CStr(n)", "s & \"a\""] {
        assert_eq!(
            compile(&source(value)),
            Err(LowerErrorKind::UnsupportedNode),
            "{value}"
        );
    }
}
