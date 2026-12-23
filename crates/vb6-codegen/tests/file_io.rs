//! File I/O statements, from source to the whole procedure's p-code.
//!
//! Frame offsets used below: the first local is at -134 when it is a 2-byte
//! type (`7a ff`) and at -136 when it is a 4-byte one (`78 ff`); parameters start
//! at +12; module variables start at offset 0 of module descriptor 0x0008.

use vb6_codegen::{lower_module, LowerErrorKind};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::bind;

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
    let module = bind(&ctx, &arena, &top, &spans, &visibility);
    lower_module(&module, &arena, 0x0008).map(|mut lowered| lowered.procs.remove(0).code)
        .map_err(|error| error.kind)
}

/// The p-code of a `Sub` with the given declarations and statements.
fn body(statements: &str) -> Result<Vec<u8>, LowerErrorKind> {
    compile(&format!("Sub S()\n{statements}\nEnd Sub\n"))
}

fn hex(text: &str) -> Vec<u8> {
    text.split_whitespace().map(|b| u8::from_str_radix(b, 16).unwrap()).collect()
}

#[track_caller]
fn check(statements: &str, expected: &str) {
    assert_eq!(body(statements), Ok(hex(expected)), "{statements}");
}

#[track_caller]
fn check_module(source: &str, expected: &str) {
    assert_eq!(compile(source), Ok(hex(expected)), "{source}");
}

#[track_caller]
fn rejects(statements: &str, error: LowerErrorKind) {
    assert_eq!(body(statements), Err(error), "{statements}");
}

// ── Open ─────────────────────────────────────────────────────────────────────

#[test]
fn open_modes_and_clauses() {
    // path, channel, length -1, mode, access | lock << 4
    check(r#"Open "a" For Input As #1"#, "1b 00 00 f4 01 f4 ff fe 5d 01 00 14");
    check(r#"Open "a" For Output As 2"#, "1b 00 00 f4 02 f4 ff fe 5d 02 00 14");
    check(r#"Open "a" As #1"#, "1b 00 00 f4 01 f4 ff fe 5d 04 00 14");
    check(r#"Open "a" For Append Lock Write As #1"#, "1b 00 00 f4 01 f4 ff fe 5d 08 20 14");
    check(r#"Open "a" For Binary Access Read Write Shared As #1"#, "1b 00 00 f4 01 f4 ff fe 5d 20 43 14");
    check(r#"Open "a" For Random Access Read Lock Read As #1"#, "1b 00 00 f4 01 f4 ff fe 5d 04 31 14");
    check(r#"Open "a" For Random Access Write Lock Read Write As #1"#, "1b 00 00 f4 01 f4 ff fe 5d 04 12 14");
}

#[test]
fn open_with_variables_and_length() {
    check(
        "Dim p As String\nDim f As Integer\nOpen p For Random As f Len = 128",
        // p at -136, f at -138; 128 does not fit the one-byte form
        "6c 78 ff 6b 76 ff f3 80 00 fe 5d 04 00 14",
    );
    check(
        "Dim n As Long\nOpen \"a\" For Random As #n Len = n",
        "1b 00 00 6c 78 ff e4 6c 78 ff e4 fe 5d 04 00 14",
    );
}

#[test]
fn open_with_a_concatenated_path_releases_the_temporary() {
    // p at -136, the joined string's temporary at -140
    check(
        "Dim p As String\nOpen p & \"x\" For Input As #1",
        "6c 78 ff 1b 00 00 2a 23 74 ff f4 01 f4 ff fe 5d 01 00 2f 74 ff 14",
    );
}

#[test]
fn channel_literals_take_the_shortest_integer_form() {
    check("Close #127", "f4 7f fd 3d 14");
    check("Close #128", "f3 80 00 fd 3d 14");
    check("Close #511", "f3 ff 01 fd 3d 14");
}

// ── Close ────────────────────────────────────────────────────────────────────

#[test]
fn close_without_a_channel() {
    check("Close", "fd 3e 14");
}

#[test]
fn close_lists_the_last_channel_first() {
    check("Close #1", "f4 01 fd 3d 14");
    check("Close 1, #2, 3", "f4 03 fd 3d f4 02 fd 3d f4 01 fd 3d 14");
}

#[test]
fn close_with_expression_channels() {
    check("Dim f As Integer\nClose #f", "6b 7a ff fd 3d 14");
    check("Dim n As Long\nClose n", "6c 78 ff e4 fd 3d 14");
}

// ── Print # / Write # ────────────────────────────────────────────────────────

#[test]
fn print_nothing_but_the_line_end() {
    // channel, then the list: entry index and the bytes to drop
    check("Print #1,", "f4 01 ff 0e 00 00 08 00 14");
    check("Write #1,", "f4 01 ff 0f 00 00 08 00 14");
}

#[test]
fn print_values_are_pushed_last_first() {
    check("Print #1, 5; 6", "f4 06 f4 05 f4 01 ff 0e 00 00 10 00 14");
    check(
        "Dim i As Integer\nDim d As Double\nWrite #2, i, d",
        // i at -134, d at -144; a Double takes 8 bytes
        "6d 70 ff 6b 7a ff f4 02 ff 0f 00 00 14 00 14",
    );
}

#[test]
fn print_item_list_entries_share_the_constant_table() {
    // "a" and "b" take entries 0 and 1 in emission order (last item first), the
    // item list entry 2
    check(r#"Print #1, "b"; "a""#, "1b 00 00 1b 01 00 f4 01 ff 0e 02 00 10 00 14");
    // equal lists share one entry
    check(
        "Print #1, 1\nPrint #1, 2",
        "f4 01 f4 01 ff 0e 00 00 0c 00 f4 02 f4 01 ff 0e 00 00 0c 00 14",
    );
}

#[test]
fn print_trailing_and_leading_separators() {
    check("Print #1, 5;", "f4 05 f4 01 ff 0e 00 00 0c 00 14");
    check("Print #1, 5,", "f4 05 f4 01 ff 0e 00 00 0c 00 14");
    check("Print #1, ;", "f4 01 ff 0e 00 00 08 00 14");
    check("Print #1, , 5", "f4 05 f4 01 ff 0e 00 00 0c 00 14");
}

#[test]
fn print_spc_and_tab() {
    check("Print #1, Spc(3)", "f4 03 f4 01 ff 0e 00 00 0c 00 14");
    check("Print #1, Tab(9); 5", "f4 05 f4 09 f4 01 ff 0e 00 00 10 00 14");
    check("Print #1, Tab, 5", "f4 05 f4 01 ff 0e 00 00 0c 00 14");
    check(
        "Dim n As Long\nPrint #1, Spc(n),",
        "6c 78 ff e4 f4 01 ff 0e 00 00 0c 00 14",
    );
}

#[test]
fn print_every_value_type() {
    // -134 Byte, -136 Boolean, -140 Long, -144 Single, -152 Currency, -160 Date
    check(
        "Dim y As Byte\nDim b As Boolean\nDim n As Long\nDim s As Single\nDim c As Currency\nDim d As Date\nPrint #1, y; b; n; s; c; d",
        "6d 60 ff 6d 68 ff 6c 70 ff 6c 74 ff 6b 78 ff fc e0 7a ff f4 01 ff 0e 00 00 28 00 14",
    );
}

#[test]
fn print_a_variant_variable_by_address() {
    check("Dim v\nPrint #1, v", "04 6c ff f4 01 ff 0e 00 00 0c 00 14");
}

#[test]
fn print_concatenations_keep_temporaries_in_source_order() {
    // s at -136; temporaries: first item -140, second item -144
    check(
        "Dim s As String\nPrint #1, s & \"a\"; s & \"b\"",
        "6c 78 ff 1b 00 00 2a 23 70 ff 6c 78 ff 1b 01 00 2a 23 74 ff f4 01 ff 0e 02 00 10 00 32 04 00 74 ff 70 ff 14",
    );
}

macro_rules! not_implemented {
    ($name:ident, $kind:ident, $statements:literal) => {
        #[test]
        fn $name() {
            assert_eq!(body($statements), Err(LowerErrorKind::$kind));
        }
    };
}

not_implemented!(print_object, UnsupportedType, "Dim o As Object\nPrint #1, o");
not_implemented!(print_fixed_length_string, UnsupportedType, "Dim s As String * 4\nPrint #1, s");

#[test]
fn print_of_two_constant_strings_joins_them_at_run_time() {
    check(
        "Print #1, \"a\" & \"b\"",
        "1b 00 00 1b 01 00 2a 23 78 ff f4 01 ff 0e 02 00 0c 00 2f 78 ff 14",
    );
}

// ── Input # / Line Input # ───────────────────────────────────────────────────

#[test]
fn input_pushes_addresses_last_first() {
    // i at -134, s at -140
    check(
        "Dim i As Integer\nDim s As String\nInput #1, i, s",
        "04 74 ff 04 7a ff f4 01 ff 10 00 00 10 00 14",
    );
}

#[test]
fn input_addresses_of_each_storage() {
    check_module(
        "Sub S(a As Long, ByVal b As Long)\nInput #1, a, b\nEnd Sub\n",
        "04 10 00 6c 0c 00 f4 01 ff 10 00 00 10 00 14",
    );
    check_module(
        "Dim g As Long\nDim h As Double\nSub S()\nInput #1, h\nEnd Sub\n",
        "07 08 00 04 00 f4 01 ff 10 00 00 0c 00 14",
    );
    check("Static t As Long\nInput #1, t", "5f 08 00 04 00 06 00 00 f4 01 ff 10 00 00 0c 00 14");
}

not_implemented!(input_object, UnsupportedType, "Dim o As Object\nInput #1, o");
not_implemented!(input_array_element, UnsupportedNode, "Dim a(3) As Long\nInput #1, a(1)");
not_implemented!(input_fixed_length, UnsupportedType, "Dim s As String * 4\nInput #1, s");
not_implemented!(line_input_fixed_length, UnsupportedType, "Dim s As String * 4\nLine Input #1, s");

#[test]
fn line_input_into_a_string_or_variant() {
    check("Dim s As String\nLine Input #1, s", "f4 01 04 78 ff fc c0 14");
    check("Dim v\nLine Input #2, v", "f4 02 04 6c ff fc bf 14");
    rejects("Dim n As Long\nLine Input #1, n", LowerErrorKind::UnsupportedType);
}

// ── Get / Put ────────────────────────────────────────────────────────────────

#[test]
fn get_and_put_without_and_with_a_record() {
    check("Dim n As Long\nGet #1, , n", "f4 01 04 78 ff f5 04 00 00 00 fc 75 14");
    check("Dim n As Long\nGet #1, 3, n", "f4 01 f5 03 00 00 00 04 78 ff f5 04 00 00 00 fc 76 14");
    check("Dim n As Long\nPut #1, , n", "f4 01 04 78 ff f5 04 00 00 00 fc 77 14");
    check("Dim n As Long\nPut #1, n, n", "f4 01 6c 78 ff 04 78 ff f5 04 00 00 00 fc 78 14");
}

#[test]
fn get_length_of_each_type() {
    check("Dim y As Byte\nGet 1, , y", "f4 01 04 7a ff f5 01 00 00 00 fc 75 14");
    check("Dim i As Integer\nGet 1, , i", "f4 01 04 7a ff f5 02 00 00 00 fc 75 14");
    check("Dim b As Boolean\nGet 1, , b", "f4 01 04 7a ff f5 02 00 00 00 fc 75 14");
    check("Dim s As Single\nGet 1, , s", "f4 01 04 78 ff f5 04 00 00 00 fc 75 14");
    check("Dim d As Double\nGet 1, , d", "f4 01 04 74 ff f5 08 00 00 00 fc 75 14");
    check("Dim c As Currency\nGet 1, , c", "f4 01 04 74 ff f5 08 00 00 00 fc 75 14");
    check("Dim d As Date\nGet 1, , d", "f4 01 04 74 ff f5 08 00 00 00 fc 75 14");
    check("Dim s As String\nGet 1, , s", "f4 01 04 78 ff f5 00 00 00 00 fc 75 14");
    check("Dim v\nGet 1, , v", "f4 01 04 6c ff f5 ff ff ff ff fc 75 14");
}

#[test]
fn fixed_length_strings_have_their_own_operations() {
    let dim = "Dim s As String * 10\n";
    check(&format!("{dim}Get #1, , s"), "f4 01 04 68 ff f5 0a 00 00 00 ff 12 14");
    check(&format!("{dim}Get #1, 2, s"), "f4 01 f5 02 00 00 00 04 68 ff f5 0a 00 00 00 ff 13 14");
    check(&format!("{dim}Put #1, , s"), "f4 01 04 68 ff f5 0a 00 00 00 ff 14 14");
    check(&format!("{dim}Put #1, 2, s"), "f4 01 f5 02 00 00 00 04 68 ff f5 0a 00 00 00 ff 15 14");
}

#[test]
fn objects_cannot_be_read_or_written() {
    rejects("Dim o As Object\nGet #1, , o", LowerErrorKind::UnsupportedType);
    rejects("Dim o As Object\nPut #1, , o", LowerErrorKind::UnsupportedType);
}

not_implemented!(put_literal, UnsupportedNode, "Put #1, , 5");
not_implemented!(put_parenthesised, UnsupportedNode, "Dim n As Long\nPut #1, , (n)");
not_implemented!(get_array, UnsupportedNode, "Dim a(3) As Long\nGet #1, , a");

// ── Seek / Lock / Unlock / Width / Name ──────────────────────────────────────

#[test]
fn seek_takes_a_long_position() {
    check("Seek #1, 100", "f4 01 f5 64 00 00 00 fb fa 14");
    check("Dim i As Integer\nSeek i, i", "6b 7a ff 6b 7a ff e7 fb fa 14");
}

#[test]
fn lock_and_unlock_ranges() {
    check("Lock #1", "f4 01 f5 01 00 00 00 f5 00 00 00 00 fe 5e 00 00 14");
    check("Unlock #1", "f4 01 f5 01 00 00 00 f5 00 00 00 00 fe 5e 01 00 14");
    check("Lock #1, 5", "f4 01 f5 05 00 00 00 f5 00 00 00 00 fe 5e 04 00 14");
    check("Unlock #1, 5", "f4 01 f5 05 00 00 00 f5 00 00 00 00 fe 5e 05 00 14");
    check("Lock #1, 5 To 9", "f4 01 f5 05 00 00 00 f5 09 00 00 00 fe 5e 02 00 14");
    check("Unlock #1, To 9", "f4 01 f5 01 00 00 00 f5 09 00 00 00 fe 5e 03 00 14");
}

not_implemented!(width, UnsupportedNode, "Width #1, 80");

#[test]
fn name_moves_a_file() {
    // Emitted old path first; the new path is kept, and released, first.
    check(r#"Name "a" As "b""#, "1b 00 00 1b 01 00 fb fb 14");
    check(
        "Dim p As String\nName p & \"1\" As p & \"2\"",
        "6c 78 ff 1b 00 00 2a 23 70 ff 6c 78 ff 1b 01 00 2a 23 74 ff fb fb 32 04 00 74 ff 70 ff 14",
    );
}

#[test]
fn a_channel_constant_of_another_type_is_converted() {
    // the Long is narrowed, overflowing when it runs
    check("Close #100000", "f5 a0 86 01 00 e4 fd 3d 14");
    check("Close #1.5", "fa 00 00 00 00 00 00 f8 3f e5 fd 3d 14");
}

// ── Other operand forms ──────────────────────────────────────────────────────

#[test]
fn a_number_as_path_is_converted_and_kept_until_the_statement_ends() {
    // n at -136, the converted string's temporary at -140
    check(
        "Dim n As Long\nOpen n For Input As #1",
        "6c 78 ff fb fe 23 74 ff f4 01 f4 ff fe 5d 01 00 2f 74 ff 14",
    );
}

#[test]
fn print_a_byref_variant_by_its_address() {
    check_module("Sub S(v)\nPrint #1, v\nEnd Sub\n", "6c 0c 00 f4 01 ff 0e 00 00 0c 00 14");
}

#[test]
fn get_into_parameters() {
    check_module("Sub S(n As Long)\nGet #1, , n\nEnd Sub\n", "f4 01 6c 0c 00 f5 04 00 00 00 fc 75 14");
    check_module("Sub S(ByVal n As Long)\nGet #1, , n\nEnd Sub\n", "f4 01 04 0c 00 f5 04 00 00 00 fc 75 14");
}

#[test]
fn an_item_list_statement_rejects_a_whole_array() {
    rejects("Dim a(3) As Long\nPrint #1, a", LowerErrorKind::UnsupportedType);
}

not_implemented!(number_from_a_constant_copy, UnsupportedNode, "Const c = 1\nDim n As Long\nGet 1, , c");

#[test]
fn get_record() {
    let source = "Type Point\n x As Long\nEnd Type\nSub S()\nDim p As Point\nGet 1, , p\nEnd Sub\n";
    assert_eq!(compile(source), Err(LowerErrorKind::UnsupportedType));
}

#[test]
fn record_field_operands_are_refused() {
    for statement in ["Get #1, , p.x", "Put #1, , p.x", "Input #1, p.x", "Line Input #1, p.t"] {
        let source = format!("Type Point\n x As Long\n t As String\nEnd Type\nSub S()\nDim p As Point\n{statement}\nEnd Sub\n");
        assert_eq!(compile(&source), Err(LowerErrorKind::UnsupportedNode), "{statement}");
    }
}

// ── Operands made by calls ───────────────────────────────────────────────────

/// A module with `F`, returning a `String`, and `N`, taking one and returning an
/// `Integer`, followed by `S`.
fn calling(statements: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "Function F() As String\nEnd Function\n\
         Function N(ByVal x As String) As Integer\nEnd Function\n\
         Sub S()\n{statements}\nEnd Sub\n"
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
    let module = bind(&ctx, &arena, &top, &spans, &visibility);
    lower_module(&module, &arena, 0x0008)
        .map(|mut lowered| lowered.procs.remove(2).code)
        .map_err(|error| error.kind)
}

#[track_caller]
fn check_calling(statements: &str, expected: &str) {
    assert_eq!(calling(statements), Ok(hex(expected)), "{statements}");
}

const CALL_F: &str = "0b 00 00 00 00";

#[test]
fn a_called_path_is_kept_until_the_file_is_open() {
    check_calling(
        "Open F For Input As #1",
        &format!("{CALL_F} 23 78 ff f4 01 f4 ff fe 5d 01 00 2f 78 ff 14"),
    );
}

/// The record length is converted first, then the channel, then the path.
#[test]
fn open_converts_the_length_then_the_channel_then_the_path() {
    check_calling(
        "Open F() For Input As #F() Len = F()",
        &format!(
            "{CALL_F} 23 70 ff {CALL_F} 23 74 ff fc 1b {CALL_F} 23 78 ff fc 1b \
             fe 5d 01 00 32 06 00 78 ff 74 ff 70 ff 14"
        ),
    );
}

#[test]
fn name_keeps_the_new_path_first() {
    check_calling(
        "Name F() As F()",
        &format!("{CALL_F} 23 74 ff {CALL_F} 23 78 ff fb fb 32 04 00 78 ff 74 ff 14"),
    );
}

#[test]
fn seek_converts_the_position_first() {
    check_calling(
        "Seek F(), F()",
        &format!("{CALL_F} 23 74 ff fc 1b {CALL_F} 23 78 ff 50 fb fa 32 04 00 78 ff 74 ff 14"),
    );
}

#[test]
fn a_single_channel_from_a_string_is_released_after_the_close() {
    check_calling("Close #F()", &format!("{CALL_F} 23 78 ff fc 1b fd 3d 2f 78 ff 14"));
}

#[test]
fn a_number_computed_from_a_new_string_is_released_after_the_statement() {
    check("Close #Len(Chr$(65))", "f5 41 00 00 00 0b 00 00 04 00 23 78 ff 4a e4 fd 3d 2f 78 ff 14");
    check_calling(
        "Dim a As String\nLine Input #N(a & a), a",
        "6c 78 ff 6c 78 ff 2a 23 74 ff 0b 00 00 04 00 04 78 ff fc c0 2f 74 ff 14",
    );
    check_calling(
        "Dim a As String\nLock #N(a & a), N(a & a)",
        "6c 78 ff 6c 78 ff 2a 23 74 ff 0b 00 00 04 00 6c 78 ff 6c 78 ff 2a 23 70 ff \
         0b 00 00 04 00 e7 f5 00 00 00 00 fe 5e 04 00 32 04 00 74 ff 70 ff 14",
    );
}

#[test]
fn a_variant_variable_as_path_is_converted_and_kept() {
    check("Dim v\nOpen v For Input As #1", "04 6c ff fc 02 23 68 ff f4 01 f4 ff fe 5d 01 00 2f 68 ff 14");
}

/// The channels are converted, and so kept and released, last first; all are
/// released after the last file is closed.
#[test]
fn several_channels_are_released_after_the_last_close() {
    check_calling(
        "Close #F(), #F()",
        &format!(
            "{CALL_F} 23 78 ff fc 1b fd 3d {CALL_F} 23 74 ff fc 1b fd 3d \
             32 04 00 78 ff 74 ff 14"
        ),
    );
    check_calling(
        "Close #F(), #2",
        &format!("f4 02 fd 3d {CALL_F} 23 78 ff fc 1b fd 3d 2f 78 ff 14"),
    );
}

/// The last record is converted first, then the first, then the channel.
#[test]
fn lock_converts_its_operands_last_first() {
    check_calling(
        "Lock #F(), F() To F()",
        &format!(
            "{CALL_F} 23 70 ff fc 1b {CALL_F} 23 74 ff 50 {CALL_F} 23 78 ff 50 \
             fe 5e 02 00 32 06 00 78 ff 74 ff 70 ff 14"
        ),
    );
}

#[test]
fn get_and_put_convert_the_record_before_the_channel() {
    for (statement, operation) in [("Get", "fc 76"), ("Put", "fc 78")] {
        check_calling(
            &format!("Dim n As Long\n{statement} #F(), F(), n"),
            &format!(
                "{CALL_F} 23 70 ff fc 1b {CALL_F} 23 74 ff 50 04 78 ff f5 04 00 00 00 \
                 {operation} 32 04 00 74 ff 70 ff 14"
            ),
        );
    }
}

/// Where the channel of `Input #` keeps a string, the statement is not
/// implemented.
#[test]
fn a_kept_string_in_an_input_channel_is_refused() {
    assert_eq!(
        calling("Dim a As String\nInput #N(a & a), a"),
        Err(LowerErrorKind::UnsupportedNode)
    );
}
