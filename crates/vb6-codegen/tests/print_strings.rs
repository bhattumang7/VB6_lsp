//! Strings that `Print #` and `Write #` make for their values are kept in
//! temporaries, taken in source order, and released after the statement.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

/// The code of `S`, which has the `Long` `n` at -88, the `String`s `a` and `b`
/// at -8C and -90; `F` returns a `String`, `G` takes one.
fn code(body: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "Function F() As String\nEnd Function\nFunction G(x As String) As Long\nEnd Function\n\
         Function V()\nEnd Function\n\
         Sub S()\nDim n As Long\nDim a As String\nDim b As String\n{body}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    match lowered.result.as_ref().err() {
        Some(error) => Err(*error),
        None => Ok(lowered.module().procs[3].code.clone()),
    }
}

#[track_caller]
fn check(body: &str, expected: &str) {
    assert_eq!(code(body), Ok(bytes(expected)), "{body}");
}

#[test]
fn a_returned_string_is_kept_and_released() {
    check("Print #1, F()", "0b 00 00 00 00 23 6c ff f4 01 ff 0e 01 00 0c 00 2f 6c ff 14");
    check("Write #1, F()", "0b 00 00 00 00 23 6c ff f4 01 ff 0f 01 00 0c 00 2f 6c ff 14");
}

#[test]
fn a_converted_number_is_kept_and_released() {
    check(
        "Print #1, CStr(n)",
        "6c 78 ff fb fe 23 6c ff f4 01 ff 0e 00 00 0c 00 2f 6c ff 14",
    );
}

/// The values are pushed last first; the temporaries follow the source.
#[test]
fn several_strings_are_taken_in_source_order() {
    check(
        "Write #1, F(); CStr(n)",
        "6c 78 ff fb fe 23 68 ff 0b 00 00 00 00 23 6c ff f4 01 ff 0f 01 00 10 00 \
         32 04 00 6c ff 68 ff 14",
    );
}

#[test]
fn a_join_with_a_returned_string_keeps_its_parts_first() {
    check(
        "Print #1, F() & a; b",
        "6c 70 ff 0b 00 00 00 00 23 6c ff 6c 74 ff 2a 23 68 ff f4 01 ff 0e 01 00 10 00 \
         32 04 00 6c ff 68 ff 14",
    );
}

#[test]
fn a_string_used_to_compute_a_number_is_released_after_the_statement() {
    check(
        "Print #1, Len(a & b)",
        "6c 74 ff 6c 70 ff 2a 23 6c ff 4a f4 01 ff 0e 00 00 0c 00 2f 6c ff 14",
    );
    check(
        "Print #1, Len(F()); a = F()",
        "6c 74 ff 0b 00 00 00 00 23 68 ff fb 30 0b 00 00 00 00 23 6c ff 4a f4 01 \
         ff 0e 01 00 10 00 32 04 00 6c ff 68 ff 14",
    );
}

/// The channel is taken ahead of the values.
#[test]
fn a_string_in_the_channel_is_taken_first() {
    check(
        "Print #Len(a & b), F()",
        "0b 00 00 00 00 23 68 ff 6c 74 ff 6c 70 ff 2a 23 6c ff 4a e4 ff 0e 01 00 0c 00 \
         32 04 00 6c ff 68 ff 14",
    );
}

#[test]
fn a_string_in_a_column_is_released() {
    check(
        "Print #1, Spc(Len(a & b))",
        "6c 74 ff 6c 70 ff 2a 23 6c ff 4a e4 f4 01 ff 0e 00 00 0c 00 2f 6c ff 14",
    );
}

#[test]
fn each_statement_takes_the_temporaries_again() {
    check(
        "Print #1, F()\nPrint #1, F()",
        "0b 00 00 00 00 23 6c ff f4 01 ff 0e 01 00 0c 00 2f 6c ff \
         0b 00 00 00 00 23 6c ff f4 01 ff 0e 01 00 0c 00 2f 6c ff 14",
    );
}

/// Two constants at the head of a chain are joined at run time, and the
/// result is kept for the join that goes on.
#[test]
fn a_chain_after_two_constants_joins_them_at_run_time() {
    check(
        "Print #1, \"a\" & \"b\" & a",
        "1b 00 00 1b 01 00 2a 23 6c ff 6c 74 ff 2a 23 68 ff f4 01 ff 0e 02 00 0c 00 \
         32 04 00 6c ff 68 ff 14",
    );
    check(
        "b = \"a\" & \"b\" & a",
        "1b 00 00 1b 01 00 2a 23 6c ff 6c 74 ff 2a 31 70 ff 2f 6c ff 14",
    );
    check(
        "If \"a\" & \"b\" & a = b Then\nEnd If",
        "1b 00 00 1b 01 00 2a 23 6c ff 6c 74 ff 2a 23 68 ff 6c 70 ff fb 30 \
         32 04 00 6c ff 68 ff 1c 20 00 14",
    );
}

/// Parentheses change only the order the joins are made in; numbers are
/// converted whether or not they are constants.
#[test]
fn joins_on_both_sides_are_each_kept() {
    check(
        "b = (\"a\" & a) & (1 & b)",
        "1b 00 00 6c 74 ff 2a 23 68 ff f4 01 fb fd 23 6c ff 6c 70 ff 2a 23 64 ff 2a \
         31 70 ff 32 06 00 6c ff 68 ff 64 ff 14",
    );
}

#[test]
fn a_dollar_function_result_is_kept_for_the_statement() {
    check(
        "Print #1, Chr$(65)",
        "f5 41 00 00 00 0b 00 00 04 00 23 6c ff f4 01 ff 0e 01 00 0c 00 2f 6c ff 14",
    );
    check(
        "Print #1, Len(Chr$(65))",
        "f5 41 00 00 00 0b 00 00 04 00 23 6c ff 4a f4 01 ff 0e 01 00 0c 00 2f 6c ff 14",
    );
}

/// A join with a plain function's result joins `Variant`s, wherever the
/// function stands.
#[test]
fn a_plain_function_result_in_a_longer_join() {
    check(
        "b = a & a & Chr(65)",
        "6c 74 ff 6c 74 ff 2a 46 50 ff f5 41 00 00 00 04 60 ff 0a 00 00 08 00 04 60 ff fb ef 40 ff 60 31 70 ff 36 06 00 50 ff 60 ff 40 ff 14",
    );
    check(
        "b = Chr(65) & (a & a)",
        "f5 41 00 00 00 04 60 ff 0a 00 00 08 00 04 60 ff 6c 74 ff 6c 74 ff 2a 46 50 ff fb ef 40 ff 60 31 70 ff 36 06 00 60 ff 50 ff 40 ff 14",
    );
}

macro_rules! not_implemented {
    ($name:ident, $message:literal, $body:literal) => {
        #[test]
        #[should_panic(expected = $message)]
        fn $name() {
            let _ = code($body);
        }
    };
}

not_implemented!(call_with_a_string_argument, "call's string or Variant result", "Print #1, G(F())");
not_implemented!(variant_result, "Variant result", "Print #1, V()");
not_implemented!(variant_result_in_a_number, "Variant result", "Print #Len(V()), a");
not_implemented!(argument_needing_a_temporary, "call's string or Variant result", "Print #1, Len(F()) + G(a & b)");
not_implemented!(converted_variant_in_a_length, "call's string or Variant result", "Dim v\nPrint #1, Len(CStr(v))");
