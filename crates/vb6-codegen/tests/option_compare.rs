//! What `Option Compare` changes in the code of a module.

use vb6_codegen::{lower_module, ModuleCode};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind, CompareMode};

const MODES: [CompareMode; 3] = [CompareMode::Binary, CompareMode::Text, CompareMode::Database];

/// Lower `body` as the body of a procedure in a module with the given compare
/// mode. Binary and Text come from the source; the front end has no spelling
/// for Database outside its host, so that mode is set on the bound module.
fn lower(mode: CompareMode, body: &str) -> ModuleCode {
    let option = match mode {
        CompareMode::Text => "Option Compare Text\n",
        _ => "Option Compare Binary\n",
    };
    let source = format!("{option}Sub S()\n{body}End Sub\n");
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let mut bound = bind(&ctx, &arena, &top, &spans, &visibility);
    if mode == CompareMode::Database {
        bound.option_compare = mode;
    } else {
        assert_eq!(bound.option_compare, mode);
    }
    lower_module(&bound, &arena, 0x0008).expect("lowers")
}

fn code(mode: CompareMode, body: &str) -> Vec<u8> {
    lower(mode, body).procs.remove(0).code
}

/// Check the whole code of `body` in each mode, `text` being the code both
/// text modes give.
fn check(body: &str, binary: &[u8], text: &[u8]) {
    for mode in MODES {
        let expected = if mode == CompareMode::Binary { binary } else { text };
        assert_eq!(code(mode, body), expected, "{mode:?}: {body}");
    }
}

/// `code` with the byte at each position replaced.
fn replaced(code: &[u8], changes: &[(usize, u8)]) -> Vec<u8> {
    let mut code = code.to_vec();
    for &(at, byte) in changes {
        code[at] = byte;
    }
    code
}

const OPERATORS: [(&str, u8); 7] = [
    ("=", 0x30),
    ("<>", 0x3d),
    ("<=", 0x4a),
    (">=", 0x57),
    ("<", 0x64),
    (">", 0x71),
    ("Like", 0x7e),
];

#[test]
fn string_operators_compare_text() {
    for (operator, binary) in OPERATORS {
        let body = format!("Dim a As String, b As String, r As Boolean\nr = a {operator} b\n");
        // Load both, compare, store.
        let expected = [0x6c, 0x78, 0xff, 0x6c, 0x74, 0xff, 0xfb, binary, 0x70, 0x72, 0xff, 0x14];
        check(&body, &expected, &replaced(&expected, &[(7, binary + 2)]));
    }
}

#[test]
fn numbers_compare_the_same_in_every_mode() {
    let body = "Dim a As Long, r As Boolean\nr = a = 1\nr = a < 2\n";
    let binary = code(CompareMode::Binary, body);
    check(body, &binary, &binary);
}

#[test]
fn concatenation_is_not_a_comparison() {
    let body = "Dim a As String, r As String\nr = a & a\n";
    let binary = code(CompareMode::Binary, body);
    check(body, &binary, &binary);
}

#[test]
fn a_string_case_value_and_is_clause_compare_text() {
    let body = concat!(
        "Dim s As String, n As Long\n",
        "Select Case s\n",
        "Case \"a\"\n",
        "n = 1\n",
        "Case Is > \"b\"\n",
        "n = 2\n",
        "End Select\n",
    );
    let binary = code(CompareMode::Binary, body);
    let at = |second: u8| {
        binary.windows(2).position(|w| w == [0xfb, second]).expect("comparison") + 1
    };
    let (equal, greater) = (at(0x30), at(0x71));
    check(body, &binary, &replaced(&binary, &[(equal, 0x32), (greater, 0x73)]));
}

#[test]
fn a_range_test_is_chosen_by_the_subjects_type_and_the_mode() {
    let cases: [(&str, &str, u8, u8); 7] = [
        ("Byte", "1 To 2", 0x84, 0x84),
        ("Integer", "1 To 2", 0x85, 0x85),
        ("Long", "1 To 2", 0x86, 0x86),
        ("Single", "1 To 2", 0x87, 0x87),
        ("Double", "1 To 2", 0x88, 0x88),
        ("Currency", "1 To 2", 0x89, 0x89),
        ("String", "\"a\" To \"b\"", 0x8b, 0x8d),
    ];
    for (ty, range, binary, text) in cases {
        let body = format!(
            "Dim s As {ty}, n As Long\nSelect Case s\nCase {range}\nn = 1\nEnd Select\n"
        );
        for mode in MODES {
            let expected = if mode == CompareMode::Binary { binary } else { text };
            let code = code(mode, &body);
            // The range test is followed by the branch past the case body.
            let tests: Vec<u8> = code
                .windows(3)
                .filter(|w| w[0] == 0xfb && (0x84..=0x8e).contains(&w[1]) && w[2] == 0x1c)
                .map(|w| w[1])
                .collect();
            assert_eq!(tests, [expected], "{mode:?} {ty}: {code:x?}");
        }
    }
}

#[test]
fn a_long_range_case_is_the_whole_select() {
    let body = "Dim s As Long, n As Long\nSelect Case s\nCase 1 To 2\nn = 3\nEnd Select\n";
    let expected = code(CompareMode::Binary, body);
    assert_eq!(
        expected,
        [
            0x6c, 0x78, 0xff, 0x71, 0x70, 0xff, // subject into its temporary
            0x6c, 0x70, 0xff, 0xf5, 1, 0, 0, 0, 0xf5, 2, 0, 0, 0, 0xfb, 0x86, //
            0x1c, 0x20, 0, 0xf5, 3, 0, 0, 0, 0x71, 0x74, 0xff, 0x14
        ]
    );
    check(body, &expected, &expected);
}

#[test]
fn instr_takes_the_modules_compare_mode() {
    for (arguments, start) in [("a, b", 1u8), ("3, a, b", 3)] {
        let body = format!("Dim a As String, b As String, n As Long\nn = InStr({arguments})\n");
        for mode in MODES {
            let start = [0xf5, start, 0, 0, 0];
            let mut expected = start.to_vec();
            expected.extend([0x6c, 0x78, 0xff, 0x6c, 0x74, 0xff]);
            expected.extend([0xf5, mode as u8, 0, 0, 0, 0xfe, 0xfd, 0x71, 0x70, 0xff, 0x14]);
            assert_eq!(code(mode, &body), expected, "{mode:?}");
        }
    }
}

#[test]
fn comparing_a_runtime_string_uses_the_text_form() {
    for (operator, binary) in [("=", 0x2f), ("<>", 0x3c), ("<", 0x63), (">", 0x70)] {
        let body = format!("Dim a As String, r As Boolean\nr = a {operator} Chr(65)\n");
        let binary_code = code(CompareMode::Binary, &body);
        let at = binary_code
            .windows(2)
            .position(|w| w == [0xfb, binary])
            .unwrap_or_else(|| panic!("no comparison for {operator}: {binary_code:x?}"));
        check(&body, &binary_code, &replaced(&binary_code, &[(at + 1, binary + 2)]));
    }
}
