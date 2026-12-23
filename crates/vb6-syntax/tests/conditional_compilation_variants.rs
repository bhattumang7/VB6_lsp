//! Operands of a directive that are reached by name, and `Empty`, `Null` and `CVar`: the type
//! of a result follows from the values, and whole numbers take a wider type instead of
//! overflowing.

mod common;
use common::parse;
use vb6_syntax::frontend::ast::ExprNode;

const INVALID_PROCEDURE_CALL: u32 = 5;
const OVERFLOW: u32 = 6;
const DIVISION_BY_ZERO: u32 = 11;
const TYPE_MISMATCH: u32 = 13;
const OBJECT_NOT_SET: u32 = 91;
const INVALID_USE_OF_NULL: u32 = 94;

/// The procedure kept when `cond` decides, and the errors, placed from the start of the `#If`.
fn run(preamble: &str, cond: &str) -> (String, Vec<(u32, u32, u32)>) {
    let src = format!("{preamble}#If {cond} Then\nSub Yes()\nEnd Sub\n#Else\nSub No()\nEnd Sub\n#End If\n");
    let p = parse(&src);
    assert_eq!(p.top.len(), 1, "{preamble}{cond}");
    let ExprNode::ProcDecl { name, .. } = p.node(p.top[0]) else { panic!("{cond}: no procedure") };
    let at = preamble.len() as u32;
    (p.name(*name).to_string(), p.found.iter().map(|f| (f.0, f.1 - at, f.2)).collect())
}

fn all_hold(preamble: &str, conds: &[&str]) {
    for cond in conds {
        assert_eq!(run(preamble, cond), ("Yes".to_string(), vec![]), "{preamble}{cond} should be true");
    }
}

fn none_hold(preamble: &str, conds: &[&str]) {
    for cond in conds {
        assert_eq!(run(preamble, cond), ("No".to_string(), vec![]), "{preamble}{cond} should be false");
    }
}

/// Each condition is reported with `code` at its `#If`, and the branch is not taken.
fn all_fail(preamble: &str, code: u32, conds: &[&str]) {
    for cond in conds {
        assert_eq!(run(preamble, cond), ("No".to_string(), vec![(code, 0, 3)]), "{preamble}{cond}");
    }
}

#[test]
fn an_integer_that_outgrows_its_type_becomes_a_long() {
    let pre = "#Const A = 32767\n#Const B = -32767 - 1\n";
    all_hold(pre, &["A + 1 = 32768", "1 + A = 32768", "-A - 2 = -32769", "A * 2 = 65534", "-B = 32768", "Abs(B) = 32768", "B \\ -1 = 32768", "B Mod -1 = 0"]);
    all_fail(pre, OVERFLOW, &["CInt(A) + 1", "CInt(B) \\ -1", "-CInt(B)", "Abs(CInt(B))", "CInt(B) Mod -1"]);
}

#[test]
fn a_long_that_outgrows_its_type_becomes_a_double() {
    let pre = "#Const A = 2147483647\n#Const B = -2147483647 - 1\n";
    all_hold(pre, &["A + 1 = 2147483648#", "B - 1 = -2147483649#", "A * 4 = 8589934588#", "-B = 2147483648#", "Abs(B) = 2147483648#", "B Mod -1 = 0"]);
    all_fail(pre, OVERFLOW, &["B \\ -1"]);
}

#[test]
fn a_byte_grows_through_integer_to_long() {
    let pre = "#Const A = CByte(200)\n";
    all_hold(pre, &["A + A = 400", "CByte(1) - A = -199", "A * A = 40000", "-A = -200", "Not A = 55", "A + CByte(1) = 201", "A = CByte(200)"]);
}

#[test]
fn a_single_stays_one_until_it_is_too_large() {
    let pre = "#Const A = 1E38!\n#Const B = 1!\n";
    all_hold(pre, &["A * 100 > 9E39", "(B / 3) & \"\" = \"0.3333333\"", "(B + 0.1!) & \"\" = \"1.1\"", "(B / 3&) & \"\" = \"0.333333333333333\""]);
    all_fail(pre, DIVISION_BY_ZERO, &["B / Empty"]);
}

#[test]
fn a_double_overflows() {
    let pre = "#Const A = 1E308\n";
    all_fail(pre, OVERFLOW, &["A * 10 > 0", "A * 10 / 10 = A", "A + A > 0", "-A - A < 0", "A ^ 2 > 0"]);
}

#[test]
fn doubles_reached_by_name_have_no_spare_bits() {
    all_hold("#Const A = 1E16\n", &["(A + 1) - A = 0"]);
    all_hold("", &["(1E16 + 1) - 1E16 = 1"]);
}

#[test]
fn division_by_zero_and_zero_by_zero() {
    let pre = "#Const Z = 0\n#Const D = 0#\n#Const N = 1\n";
    all_fail(pre, DIVISION_BY_ZERO, &["N / Z", "N / D", "N \\ Z", "N Mod Z", "Z \\ Z", "N / Empty"]);
    all_fail(pre, OVERFLOW, &["Z / Z", "D / D", "Empty / Empty"]);
}

#[test]
fn a_currency_takes_other_numbers_and_text_into_a_currency() {
    let pre = "#Const C = 1.5@\n#Const T = \"0.25\"\n";
    all_hold(pre, &["C + 1 = 2.5@", "C - 0.25 = 1.25@", "C + T = 1.75@", "T - C = -1.25@", "C * 2 = 3@", "(C * 0.5) = 0.75", "C * T = 0.375"]);
    let pre = "#Const C = 922337203685477.5807@\n";
    all_fail(pre, OVERFLOW, &["C + 1", "C * 2", "C + 1E300", "-C - 1"]);
}

#[test]
fn dates_keep_their_type_while_they_are_dates() {
    let pre = "#Const D = #1/1/2000#\n#Const L = #12/31/9999#\n";
    all_hold(pre, &[
        "D + 1 & \"\" = \"1/2/2000\"",
        "1 + D & \"\" = \"1/2/2000\"",
        "D - 1 & \"\" = \"12/31/1999\"",
        "D - #12/31/1999# & \"\" = \"1\"",
        "L + 1 & \"\" = \"2958466\"",
        "-L & \"\" = \"-2958465\"",
        "Abs(D) & \"\" = \"1/1/2000\"",
        "Int(D + 0.5) & \"\" = \"1/1/2000\"",
        "D * 1 & \"\" = \"36526\"",
        "D + D & \"\" = \"1/1/2100\"",
    ]);
}

#[test]
fn text_is_a_double_in_arithmetic_and_joined_by_a_plus_sign() {
    let pre = "#Const S = \"2\"\n#Const T = \"3\"\n";
    all_hold(pre, &["S + T = \"23\"", "S + 1 = 3", "S * T = 6", "S - T = -1", "T / S = 1.5", "-S = -2", "S ^ T = 8", "Abs(\"-2\") = S * 1"]);
}

#[test]
fn text_beside_a_whole_operator_is_a_long_or_else_a_boolean() {
    let pre = "#Const N = 6\n#Const T = \"True\"\n#Const D = \"2.5\"\n#Const X = \"x\"\n";
    all_hold(pre, &["(N And T) = 6", "Not T = False", "(T Or 0) = -1", "(N And D) = 2", "N \\ D = 3", "(T Xor T) = False"]);
    all_fail(pre, TYPE_MISMATCH, &["N And X", "Not X", "Null And X"]);
    all_fail("#Const T = \"True\"\n", TYPE_MISMATCH, &["\"True\" And 1", "Not \"True\"", "\"True\" \\ 1"]);
}

#[test]
fn booleans_stay_booleans_only_among_themselves() {
    let pre = "#Const B = True\n";
    all_hold(pre, &[
        "(B And B) & \"\" = \"True\"",
        "(B And 1) & \"\" = \"1\"",
        "(B Xor B) & \"\" = \"False\"",
        "(Not B) & \"\" = \"False\"",
        "(B + 0) & \"\" = \"-1\"",
        "(B + Empty) & \"\" = \"-1\"",
        "(B \\ B) & \"\" = \"1\"",
        "(-B) & \"\" = \"1\"",
        "Abs(B) & \"\" = \"1\"",
        "Int(B) & \"\" = \"-1\"",
    ]);
}

#[test]
fn a_boolean_beside_a_byte_is_the_low_byte_of_its_number() {
    all_hold("#Const B = True\n", &["B = CByte(255)", "CByte(255) = B", "B > CByte(1)"]);
    none_hold("#Const B = True\n", &["B = CByte(1)", "B = 255"]);
}

#[test]
fn empty_is_zero_or_no_text() {
    all_hold("", &[
        "Empty = 0",
        "Empty = \"\"",
        "Empty = Empty",
        "Empty + Empty = 0",
        "(Empty + \"a\") = \"a\"",
        "(\"a\" + Empty) = \"a\"",
        "(Empty & 1) = \"1\"",
        "Empty - 5 = -5",
        "5 - Empty = 5",
        "Empty * 5 = 0",
        "Not Empty = -1",
        "-Empty = 0",
        "2 ^ Empty = 1",
        "Len(Empty) = 0",
        "CStr(Empty) = \"\"",
        "CDate(Empty) = 0",
    ]);
    none_hold("", &["Empty", "Empty = \"0\"", "Empty * 1.5"]);
    all_fail("", TYPE_MISMATCH, &["Empty - \"a\"", "Empty * \"a\""]);
}

#[test]
fn null_makes_null_unless_the_other_operand_decides() {
    all_hold("", &[
        "Null Or 1",
        "(Null Or 6) = 6",
        "(6 Or Null) = 6",
        "(Null And 0) = 0",
        "(0 And Null) = 0",
        "Null Imp 1",
        "(Null Imp 6) = 6",
        "(0 Imp Null) = -1",
        "(6 Imp Null) = -7",
        "(Null & \"a\") = \"a\"",
        "(\"a\" & Null) = \"a\"",
    ]);
    all_fail("", INVALID_USE_OF_NULL, &[
        "Null + 1", "1 - Null", "Null * 1", "1 / Null", "Null ^ 2", "Null \\ 0", "1 Mod Null", "Null And 1", "Null Or 0",
        "Null Xor 1", "1 Eqv Null", "Null Imp 0", "-1 Imp Null", "Not Null", "-Null", "Null & Null", "Null = Null",
        "Null < 1", "Null Like \"a\"", "\"a\" Like Null", "Null + \"a\"", "Abs(Null)", "Int(Null)", "Fix(Null)", "Sgn(Null)",
        "Len(Null)", "LenB(Null)", "CStr(Null)", "CInt(Null)", "CBool(Null)", "CDate(Null)", "CVErr(Null)", "CVar(Null)",
    ]);
    // Text is made a number before the other operand is looked at, except beside a plus sign.
    all_fail("", TYPE_MISMATCH, &["Null - \"a\"", "\"a\" * Null", "Null / \"a\"", "Null + CVErr(1)"]);
}

#[test]
fn a_number_is_less_than_text_when_neither_was_written_out() {
    let pre = "#Const S = \"1.0\"\n#Const N = 1\n#Const B = True\n";
    all_hold(pre, &["N < S", "S > N", "S <> N", "B < S", "N < CVar(\"\")"]);
    none_hold(pre, &["N = S", "S = N", "N > S"]);
}

#[test]
fn a_number_written_out_reads_text_reached_by_name_as_a_number() {
    let pre = "#Const S = \"1.0\"\n#Const T = \"x\"\n#Const B = \"True\"\n#Const D = \"1/2/2000\"\n#Const M = \"-1E20\"\n";
    all_hold(pre, &[
        "S = 1", "1 = S", "S < 2", "2 > S", "1@ = S", "True = B", "B = True", "#1/2/2000# = D", "D > #1/1/2000#",
        // What the type cannot hold is above it, or below it when it is negative.
        "1 < T", "T > 1", "True < T", "1@ < T", "#1/1/2000# < T", "1@ > M", "#1/1/2000# > M", "#1/1/2000# < CVar(\"1E20\")",
        "CByte(1) = S", "1& = S", "1! = S", "1# = S",
        // A Single is compared with the Double of the text.
        "0.5! = CVar(\"0.5\")", "0.1! <> CVar(\"0.1\")", "0.1! = \"0.1\"",
    ]);
}

#[test]
fn a_double_is_rounded_to_the_single_it_meets() {
    let pre = "#Const S = 0.1!\n#Const D = 0.1\n";
    all_hold(pre, &["S = D", "D = S", "S = 0.1", "0.1! = D", "S < 1E300", "-1E300 < S"]);
    all_hold("", &["0.1! = 0.1", "0.1! < 1E300"]);
}

#[test]
fn a_number_is_rounded_to_the_currency_it_meets() {
    let pre = "#Const C = 1@\n";
    all_hold(pre, &["C = 1.00004", "1.00004 = C", "C < 1.00006", "C < 1E300", "C > -1E300", "C = 1", "C = 1!"]);
}

#[test]
fn error_values_compare_only_with_each_other() {
    all_hold("", &["CVErr(5) = CVErr(5)", "CVErr(5) < CVErr(6)"]);
    all_fail("", TYPE_MISMATCH, &["CVErr(5) = 5", "CVErr(5) = Null", "CVErr(5) + 1", "CVErr(5) & \"\"", "Not CVErr(5)", "Len(CVErr(5))"]);
}

#[test]
fn the_power_of_variants_is_a_double() {
    let pre = "#Const A = 2\n#Const N = -8\n";
    all_hold(pre, &["A ^ 3 = 8", "N ^ 3 = -512", "(A ^ 2) & \"\" = \"4\"", "0 ^ Empty = 1"]);
    all_fail(pre, INVALID_PROCEDURE_CALL, &["N ^ 0.5", "Empty ^ N"]);
    all_fail(pre, INVALID_USE_OF_NULL, &["A ^ Null"]);
    all_fail(pre, TYPE_MISMATCH, &["Null ^ \"a\""]);
    all_fail(pre, OBJECT_NOT_SET, &["CVar(Nothing) = 1"]);
}
