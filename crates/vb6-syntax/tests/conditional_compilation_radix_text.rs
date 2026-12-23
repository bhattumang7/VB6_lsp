//! Hexadecimal and octal numbers written as text, converted to numbers in directive
//! expressions: the prefixes, the digits, the sign of wide values, the blanks around them,
//! and the errors, reported on the directive.

mod common;
use common::parse;
use vb6_syntax::frontend::ast::ExprNode;

const OVERFLOW: u32 = 6;
const TYPE_MISMATCH: u32 = 13;

fn run(cond: &str) -> (String, Vec<(u32, u32, u32)>) {
    let src = format!("#If {cond} Then\nSub Yes()\nEnd Sub\n#Else\nSub No()\nEnd Sub\n#End If\n");
    let p = parse(&src);
    let name = match p.top.first().map(|n| p.node(*n)) {
        Some(ExprNode::ProcDecl { name, .. }) => p.name(*name).to_string(),
        _ => String::new(),
    };
    (name, p.found)
}

fn yes(cond: &str) {
    assert_eq!(run(cond), ("Yes".to_string(), vec![]), "{cond}");
}
fn no(cond: &str) {
    assert_eq!(run(cond), ("No".to_string(), vec![]), "{cond}");
}
/// The directive is reported with `code` at its `#If`, and its branch is not taken.
fn fails(cond: &str, code: u32) {
    assert_eq!(run(cond), ("No".to_string(), vec![(code, 0, 3)]), "{cond}");
}

/// The text `text` converts to the number that the expression `value` gives.
fn reads(text: &str, value: &str) {
    yes(&format!("\"{text}\" * 1 = {value}"));
}

/// Converting the text `text` to a number raises `code`.
fn refused(text: &str, code: u32) {
    fails(&format!("\"{text}\" * 1 = 0"), code);
}

#[test]
fn prefixes_and_digit_letters_in_either_case() {
    for text in ["&H1F", "&h1f", "&H1f"] {
        reads(text, "31");
    }
    for text in ["&O17", "&o17", "&17"] {
        reads(text, "15");
    }
    reads("&017", "15");
    reads("&0", "0");
    no("\"&H10\" * 1 <> 16");
}

#[test]
fn values_up_to_31_bits_are_positive() {
    reads("&H7FFF", "32767");
    reads("&H8000", "32768");
    reads("&HFFFF", "65535");
    reads("&H10000", "65536");
    reads("&H7FFFFFFF", "2147483647");
    reads("&O77777", "32767");
    reads("&O100000", "32768");
    reads("&O177777", "65535");
    reads("&O17777777777", "2147483647");
}

#[test]
fn values_of_32_bits_with_the_top_one_set_are_negative() {
    reads("&H80000000", "-2147483648");
    reads("&H80000001", "-2147483647");
    reads("&HFFFFFFFF", "-1");
    reads("&O20000000000", "-2147483648");
    reads("&O37777777777", "-1");
}

#[test]
fn values_wider_than_32_bits_are_positive_below_the_64th_bit() {
    reads("&H100000000", "4294967296");
    reads("&HFFFFFFFFF", "68719476735");
    reads("&O40000000000", "4294967296");
    reads("&H7FFFFFFFFFFFFFFF", "2 ^ 63");
    reads("&O77777777777777777777", "2 ^ 60");
}

#[test]
fn values_with_the_64th_bit_set_are_negative() {
    reads("&H8000000000000000", "-(2 ^ 63)");
    reads("&HFFFFFFFF00000000", "-4294967296");
    reads("&HFFFFFFFF80000000", "-2147483648");
    reads("&HFFFFFFFFFFFFFFFF", "-1");
}

#[test]
fn wide_values_round_to_the_nearest_even_double() {
    reads("&H20000000000001", "2 ^ 53");
    reads("&H20000000000003", "2 ^ 53 + 4");
}

#[test]
fn leading_zeros_do_not_count() {
    reads("&H0", "0");
    reads("&O0", "0");
    reads("&H000000000000000000000000000", "0");
    reads("&H0000000000000000000000000010", "16");
    reads("&H0000000000000000FFFFFFFFFFFFFFFF", "-1");
    reads("&O000000000000000000000000017", "15");
}

#[test]
fn seventeen_to_twenty_hexadecimal_digits_overflow() {
    refused("&H10000000000000000", OVERFLOW);
    refused("&HFFFFFFFFFFFFFFFFFF", OVERFLOW);
    refused("&HFFFFFFFFFFFFFFFFFFFF", OVERFLOW);
    refused("&H000FFFFFFFFFFFFFFFFFFFF", OVERFLOW);
}

#[test]
fn more_than_twenty_digits_are_a_type_mismatch() {
    refused("&HFFFFFFFFFFFFFFFFFFFFF", TYPE_MISMATCH);
    refused("&H100000000000000000000", TYPE_MISMATCH);
    refused("&O777777777777777777777", TYPE_MISMATCH);
}

#[test]
fn a_prefix_without_digits_is_a_type_mismatch() {
    for text in ["&", "&H", "&O", "& ", "&H ", "&O "] {
        refused(text, TYPE_MISMATCH);
    }
}

#[test]
fn anything_but_digits_of_the_radix_is_a_type_mismatch() {
    for text in ["&Hg", "&H1g", "&O8", "&O18", "&OA", "&8", "&H+1", "&H-1", "&O-1", "&&H1", "&H1.5", "&H1E+1", "&HFFFFFFFFFFFFFFFFFFg"] {
        refused(text, TYPE_MISMATCH);
    }
}

#[test]
fn a_type_character_after_the_digits_is_a_type_mismatch() {
    for text in ["&H10&", "&O17&", "&H10%", "&H10#", "&H&", "&H10&&"] {
        refused(text, TYPE_MISMATCH);
    }
}

#[test]
fn blanks_may_surround_but_not_split_the_number() {
    for text in [" &H10", "&H10 ", "  &H10  ", "\t&H10\t"] {
        reads(text, "16");
    }
    for text in ["& H10", "&H 10", "&H1 0", "&H10 x"] {
        refused(text, TYPE_MISMATCH);
    }
}

#[test]
fn a_sign_or_bracket_before_the_prefix_is_a_type_mismatch() {
    for text in ["-&H10", "+&H10", "- &H10", "&H10-", "(&H10)"] {
        refused(text, TYPE_MISMATCH);
    }
}

#[test]
fn the_same_conversion_serves_functions_and_comparisons() {
    yes("CDbl(\"&HFFFF\") = 65535");
    yes("CLng(\"&HFFFFFFFF\") = -1");
    yes("\"&HFFFF\" = 65535");
    yes("Not CBool(\"&H0\")");
    yes("CBool(\"&O1\")");
    fails("CBool(\"&H\")", TYPE_MISMATCH);
}

#[test]
fn each_whole_number_type_reads_its_own_count_of_digits() {
    yes("CInt(\"&HFFFF\") = -1");
    yes("CInt(\"&H8000\") = -32768");
    yes("CInt(\"&H7FFF\") = 32767");
    yes("CInt(\"&HFFFF8000\") = -32768");
    // Past 32 bits only the lowest 16 count.
    yes("CInt(\"&H100012345\") = 9029");
    yes("CInt(\"&HFFFFFFFFFFFF\") = -1");
    yes("CByte(\"&H1000000FF\") = 255");
    yes("CCur(\"&O100000000000000\") = 4398046511104#");
    yes("CLng(\"&HFFFF\") = 65535");
    yes("CLng(\"&O37777777777\") = -1");
    yes("CByte(\"&HFF\") = 255");
    yes("CSng(\"&HFFFF\") = 65535");
    yes("CCur(\"&HFFFFFFFF\") = -1");
    for (cond, code) in [
        ("CInt(\"&H10000\")", OVERFLOW),
        ("CInt(\"&HFFFFFFFFFFFFF\")", TYPE_MISMATCH),
        ("CByte(\"&H100\")", OVERFLOW),
        ("CByte(\"&HFFFF\")", OVERFLOW),
        ("CLng(\"&H100000000\")", OVERFLOW),
        ("CLng(\"&HFFFFFFFFFFF\")", OVERFLOW),
        ("CLng(\"&HFFFFFFFFFFFF\")", TYPE_MISMATCH),
        ("CSng(\"&HFFFFFFFFFFFFF\")", TYPE_MISMATCH),
        ("CCur(\"&H7FFFFFFFFFFFFFFF\")", OVERFLOW),
        ("CCur(\"&O1000000000000000\")", OVERFLOW),
        ("CCur(\"&HFFFFFFFFFFFFFFFF\")", OVERFLOW),
        ("CInt(\"&HFFFF7FFF\")", OVERFLOW),
        ("CCur(\"&HFFFFFFFFFFFFFFFFFFFFF\")", OVERFLOW),
        ("CCur(\"&HFFFFFFFFFFFFFFFFFFFFFF\")", TYPE_MISMATCH),
    ] {
        fails(cond, code);
    }
}

#[test]
fn a_constant_from_unconvertible_text_is_reported() {
    let src = "#Const A = \"&HFFFFFFFFFFFFFFFFFF\" * 1\nSub S()\nEnd Sub\n";
    assert_eq!(parse(src).found, vec![(OVERFLOW, 0, 6)]);
}
