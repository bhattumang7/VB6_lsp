//! How `#If`, `#ElseIf` and `#Const` convert text: numbers no Double holds, text that is no
//! number, the dates and Booleans text can stand for, and text that is only used as text.

mod common;
use common::{offset_of, parse};
use vb6_syntax::frontend::ast::ExprNode;

const OVERFLOW: u32 = 6;
const TYPE_MISMATCH: u32 = 13;

/// Every way of using a value as a number, or as a whole condition; `{}` stands for the text.
const NUMERIC_USES: &[&str] = &[
    "{} + 1 > 0",
    "1 + {} > 0",
    "{} - 1 > 0",
    "1 - {} > 0",
    "{} * 1 > 0",
    "1 * {} > 0",
    "{} / 1 > 0",
    "1 / {} > 0",
    "{} ^ 1 > 0",
    "1 ^ {} > 0",
    "-{} > 0",
    "+{} > 0",
    "Not {}",
    "{} And 1",
    "1 And {}",
    "{} Or 1",
    "1 Or {}",
    "{} Xor 1",
    "1 Xor {}",
    "{} Eqv 1",
    "1 Eqv {}",
    "{} Imp 1",
    "1 Imp {}",
    "{} \\ 1",
    "1 \\ {}",
    "{} Mod 1",
    "1 Mod {}",
    "{} = 1",
    "1 = {}",
    "{} <> 1",
    "{} < 1",
    "1 > {}",
    "{} <= 1",
    "1 >= {}",
    "{} = True",
    "True = {}",
    "{} <> False",
    "False < {}",
    "{}",
    "({})",
    "Abs({}) > 0",
    "Int({}) > 0",
    "Fix({}) > 0",
    "Sgn({}) > 0",
    "CBool({})",
    "CByte({}) > 0",
    "CInt({}) > 0",
    "CLng({}) > 0",
    "CSng({}) > 0",
    "CDbl({}) > 0",
    "CCur({}) > 0",
    "CVErr({})",
];

/// The name of the first procedure that is compiled, and the diagnostics.
fn kept(src: &str) -> (String, Vec<(u32, u32, u32)>) {
    let p = parse(src);
    let name = match p.top.first().map(|n| p.node(*n)) {
        Some(ExprNode::ProcDecl { name, .. }) => p.name(*name).to_string(),
        _ => String::new(),
    };
    (name, p.found)
}

fn run(preamble: &str, cond: &str) -> (String, Vec<(u32, u32, u32)>) {
    kept(&format!("{preamble}#If {cond} Then\nSub Yes()\nEnd Sub\n#Else\nSub No()\nEnd Sub\n#End If\n"))
}

fn yes(cond: &str) {
    assert_eq!(run("", cond), ("Yes".to_string(), vec![]), "{cond}");
}
fn no(cond: &str) {
    assert_eq!(run("", cond), ("No".to_string(), vec![]), "{cond}");
}
/// The directive is reported with `code` at its `#If`, and its branch is not taken.
fn fails(cond: &str, code: u32) {
    assert_eq!(run("", cond), ("No".to_string(), vec![(code, 0, 3)]), "{cond}");
}

/// Each numeric use of the text written as a literal fails with `code`.
fn every_numeric_use_fails(text: &str, code: u32) {
    let literal = format!("\"{text}\"");
    for form in NUMERIC_USES {
        fails(&form.replace("{}", &literal), code);
    }
}

#[test]
fn a_number_beyond_the_largest_double_overflows_wherever_it_is_used_as_a_number() {
    for text in ["1E400", "-1E400", "1E1073741819", " 1E400 "] {
        every_numeric_use_fails(text, OVERFLOW);
    }
}

#[test]
fn text_that_is_no_number_stays_a_type_mismatch() {
    // An exponent of too many digits leaves a digit over.
    for text in ["abc", "", "1E-9999999999999", "1E1073741820"] {
        every_numeric_use_fails(text, TYPE_MISMATCH);
    }
}

#[test]
fn a_constant_holding_such_text_fails_the_same_way_in_arithmetic() {
    for (text, code) in [("1E400", OVERFLOW), ("abc", TYPE_MISMATCH)] {
        let preamble = format!("#Const T = \"{text}\"\n");
        let start = preamble.len() as u32;
        for cond in ["T", "T + 1 > 0", "-T > 0", "Not T", "T Mod 1", "CInt(T) > 0", "CBool(T)"] {
            assert_eq!(run(&preamble, cond), ("No".to_string(), vec![(code, start, 3)]), "{text}: {cond}");
        }
    }
}

#[test]
fn the_smallest_and_largest_numbers_are_not_errors() {
    for cond in [
        "\"1E-400\" = 0",
        "\"1E-400\" * 1 = 0",
        "CDbl(\"1E-400\") = 0",
        "Not CBool(\"1E-400\")",
        "\"1.7976931348623157E308\" * 1 > 0",
    ] {
        yes(cond);
    }
    no("\"1E-400\"");
    yes("\"1.7976931348623157E308\"");
}

#[test]
fn a_const_directive_reports_the_conversion_error_on_itself() {
    for (value, code) in [
        ("\"1E400\" * 1", OVERFLOW),
        ("-\"1E400\"", OVERFLOW),
        ("CBool(\"1E400\")", OVERFLOW),
        ("CDate(\"1E400\")", TYPE_MISMATCH),
        ("CBool(\" True \")", TYPE_MISMATCH),
        ("\"abc\" + 1", TYPE_MISMATCH),
    ] {
        let src = format!("#Const A = {value}\nSub S()\nEnd Sub\n");
        assert_eq!(kept(&src), ("S".to_string(), vec![(code, 0, 6)]), "{value}");
    }
}

#[test]
fn an_elseif_condition_converts_text_as_an_if_condition_does() {
    let source = |cond: &str| {
        format!("#If False Then\nSub A()\nEnd Sub\n#ElseIf {cond} Then\nSub Yes()\nEnd Sub\n#Else\nSub No()\nEnd Sub\n#End If\n")
    };
    for (cond, name) in [("\"True\"", "Yes"), ("\" 1 \"", "Yes"), ("\"false\"", "No"), ("\"1E-400\"", "No")] {
        assert_eq!(kept(&source(cond)), (name.to_string(), vec![]), "{cond}");
    }
    for (cond, code) in [("\"1E400\"", OVERFLOW), ("\" True \"", TYPE_MISMATCH), ("\"abc\"", TYPE_MISMATCH)] {
        let src = source(cond);
        let at = offset_of(&src, "#ElseIf", 0);
        assert_eq!(kept(&src), ("No".to_string(), vec![(code, at, 7)]), "{cond}");
    }
}

#[test]
fn a_date_is_made_from_text_only_within_the_range_of_dates() {
    for cond in [
        "CDate(\"2958465\") = 2958465",
        "CDate(\"2958465.5\") = 2958465.5",
        "CDate(\"-657434\") = -657434",
        "CDate(\"-657434.5\") = -657434.5",
        "CDate(\" 1 \") = 1",
        "CDate(\"1E-400\") = 0",
    ] {
        yes(cond);
    }
    for text in [
        "1E400",
        "-1E400",
        "1E-9999999999999",
        "abc",
        "",
        "2958466",
        "2958466.5",
        "1E300",
        "-657435",
        "-657436",
        "-1E300",
    ] {
        fails(&format!("CDate(\"{text}\")"), TYPE_MISMATCH);
    }
}

/// Text and the Boolean it stands for.
const BOOLEAN_TEXTS: &[(&str, bool)] = &[
    ("True", true),
    ("true", true),
    ("TRUE", true),
    ("False", false),
    ("false", false),
    ("FALSE", false),
    ("#TRUE#", true),
    ("#FALSE#", false),
    ("1", true),
    (" 1 ", true),
    ("-1", true),
    ("0.5", true),
    ("0", false),
    (" 0 ", false),
    ("1E-400", false),
];

#[test]
fn a_condition_cbool_and_a_written_boolean_read_text_alike() {
    for &(text, truth) in BOOLEAN_TEXTS {
        let literal = format!("\"{text}\"");
        let check = |cond: String, expected: bool| if expected { yes(&cond) } else { no(&cond) };
        check(literal.clone(), truth);
        check(format!("CBool({literal})"), truth);
        check(format!("{literal} = True"), truth);
        check(format!("True = {literal}"), truth);
        check(format!("{literal} = False"), !truth);
        check(format!("False = {literal}"), !truth);
    }
}

#[test]
fn boolean_words_take_no_blanks_and_number_signs_need_capitals() {
    for text in [
        " True ", " True", "True ", " false ", "#true#", "#True#", "#false#", "#False#", " #TRUE#", "#FALSE# ", "#TRUE",
        "TRUE#", "yes",
    ] {
        let literal = format!("\"{text}\"");
        for form in ["{}", "CBool({})", "{} = True", "False = {}"] {
            fails(&form.replace("{}", &literal), TYPE_MISMATCH);
        }
    }
}

#[test]
fn text_used_as_text_is_not_converted() {
    for cond in [
        "\"1E400\" & \"x\" = \"1E400x\"",
        "Len(\"1E400\") = 5",
        "LenB(\"1E400\") = 10",
        "\"1E400\" = \"1e400\"",
        "\"1E400\" + \"x\" = \"1E400x\"",
        "CStr(\"1E400\") = \"1E400\"",
        "\"1E400\" Like \"1E*\"",
    ] {
        yes(cond);
    }
}

#[test]
fn a_constant_reached_by_name_is_compared_with_such_text_as_text() {
    for preamble in ["#Const X = 5\n", "#Const X = True\n"] {
        for (cond, name) in [("X = \"1E400\"", "No"), ("\"1E400\" = X", "No"), ("X <> \"1E400\"", "Yes")] {
            assert_eq!(run(preamble, cond), (name.to_string(), vec![]), "{preamble}{cond}");
        }
    }
}
