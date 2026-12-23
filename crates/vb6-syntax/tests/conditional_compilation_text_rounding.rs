//! The conversion functions of a directive applied to text round the digits as they are written,
//! and `CDate` refuses what no date has.

mod common;
use common::parse;
use vb6_syntax::frontend::ast::ExprNode;

const OVERFLOW: u32 = 6;
const TYPE_MISMATCH: u32 = 13;

/// The procedure kept when `cond` decides, and the errors.
fn run(preamble: &str, cond: &str) -> (String, Vec<(u32, u32, u32)>) {
    let src = format!("{preamble}#If {cond} Then\nSub Yes()\nEnd Sub\n#Else\nSub No()\nEnd Sub\n#End If\n");
    let p = parse(&src);
    assert_eq!(p.top.len(), 1, "{cond}");
    let ExprNode::ProcDecl { name, .. } = p.node(p.top[0]) else { panic!("{cond}: no procedure") };
    let at = preamble.len() as u32;
    (p.name(*name).to_string(), p.found.iter().map(|f| (f.0, f.1 - at, f.2)).collect())
}

fn yes(cond: &str) {
    assert_eq!(run("", cond), ("Yes".to_string(), vec![]), "{cond}");
}

fn fails(preamble: &str, cond: &str, code: u32) {
    assert_eq!(run(preamble, cond), ("No".to_string(), vec![(code, 0, 3)]), "{preamble}{cond}");
}

#[test]
fn whole_numbers_round_halves_to_even_by_the_digits_written() {
    for function in ["CByte", "CInt", "CLng"] {
        for (text, value) in [("2.5", 2), ("3.5", 4), ("0.5", 0), ("25E-1", 2), ("2.50000000000000000001", 3), ("2.49999999999999999999", 2)] {
            yes(&format!("{function}(\"{text}\") = {value}"));
        }
    }
    yes("CInt(\"-2.5\") = -2");
    yes("CLng(\"-2.50000000000000000001\") = -3");
}

#[test]
fn whole_numbers_end_where_their_type_does() {
    yes("CInt(\"32767.49\") = 32767");
    yes("CInt(\"-32768\") = -32768");
    yes("CLng(\"2147483647\") = 2147483647");
    yes("CLng(\"-2147483648\") = -2147483648#");
    yes("CLng(\"0E9\") = 0");
    yes("CInt(\"0E19\") = 0");
    yes("CSng(\"3.40282356E38\") > 0");
    yes("CSng(\"16777217.0000001\") = 16777216");
    for cond in [
        "CByte(\"256\")", "CByte(\"-1\")", "CInt(\"32768\")", "CInt(\"32767.5\")", "CLng(\"2147483648\")", "CLng(\"-2147483649\")",
        "CLng(\"1E10\")", "CLng(\"0E10\")", "CLng(\"1E400\")",
        "CInt(\"0E20\")", "CSng(\"3.40282357E38\")",
    ] {
        fails("", cond, OVERFLOW);
    }
}

#[test]
fn a_currency_is_exact_and_rounds_halves_to_even() {
    yes("CCur(\"0.00005\") = 0");
    yes("CCur(\"0.00015\") = 0.0002@");
    yes("CCur(\"-0.00015\") = -0.0002@");
    yes("CCur(\"922337203685477.5807\") = 922337203685477.5807@");
    yes("CCur(\"-922337203685477.5807\") = -922337203685477.5807@");
    yes("CCur(\"-922337203685477.5808\") < -922337203685477.5807@");
    fails("", "CCur(\"922337203685477.5808\")", OVERFLOW);
    fails("", "CCur(\"-922337203685477.5809\")", OVERFLOW);
    fails("", "CCur(\"1E15\")", OVERFLOW);
    fails("", "CCur(\"x\")", TYPE_MISMATCH);
}

#[test]
fn a_number_no_date_has_overflows_when_written_out_and_mismatches_by_name() {
    yes("CDate(2958465) = 2958465");
    yes("CDate(-657434) = -657434");
    for number in ["2958466", "-657435", "3000000", "1E300"] {
        fails("", &format!("CDate({number})"), OVERFLOW);
        fails(&format!("#Const X = {number}\n"), "CDate(X)", TYPE_MISMATCH);
    }
}
