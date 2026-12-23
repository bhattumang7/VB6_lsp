//! Statements nested as deep as a line can hold them are built on any thread, however small its
//! stack.

mod build_support;

use build_support::*;
use vb6_make::build::build;

const PROJECT: &str =
    "Type=Exe\r\nModule=Module1; Module1.bas\r\nStartup=\"Sub Main\"\r\nCompilationType=-1\r\n";

/// The program whose `Main` is `x = value`, the value continued over lines that each fit in a
/// piece.
fn program(test: &str, value: &str) -> Vec<u8> {
    let lines: Vec<&str> =
        value.as_bytes().chunks(1000).map(|line| std::str::from_utf8(line).unwrap()).collect();
    let folder = Folder::new(test);
    folder.write("p.vbp", PROJECT);
    folder.write(
        "Module1.bas",
        &format!(
            "Function f(ByVal a As Integer) As Integer\nEnd Function\n\
             Sub Main()\nDim x As Integer, y As Integer\nx = {}\nEnd Sub\n",
            lines.join(" _\n")
        ),
    );
    std::fs::read(build(&folder.input("p.vbp")).unwrap()).unwrap()
}

/// How many times `code` stands in the program.
fn count(program: &[u8], code: &[u8]) -> usize {
    program.windows(code.len()).filter(|window| *window == code).count()
}

#[test]
fn brackets_and_signs_nested_five_thousand_deep_leave_the_value_alone() {
    const DEPTH: usize = 5000;
    let plain = program("plain", "1");
    let brackets = format!("{}1{}", "(".repeat(DEPTH), ")".repeat(DEPTH));
    assert!(program("brackets", &brackets) == plain);
    assert!(program("signs", &format!("{}1", "- ".repeat(DEPTH))) == plain);
}

#[test]
fn calls_nested_fifteen_hundred_deep_are_each_compiled() {
    const DEPTH: usize = 1500;
    let program = program("calls", &format!("{}1{}", "f(".repeat(DEPTH), ")".repeat(DEPTH)));
    // The innermost argument, every call on the result of the one before, and the store.
    let mut code = vec![0xf4, 1];
    code.extend([0x0b, 0, 0, 4, 0].repeat(DEPTH));
    code.push(0x70);
    assert_eq!(count(&program, &code), 1);
}

#[test]
fn a_sum_of_two_thousand_variables_is_compiled_from_the_left() {
    const TERMS: usize = 2000;
    let program = program("sum", &format!("y{}", " + y".repeat(TERMS)));
    // The first variable, then each further one and its addition, and the store.
    let y = (-0x88i16).to_le_bytes();
    let mut code = vec![0x6b, y[0], y[1]];
    code.extend([0x6b, y[0], y[1], 0xa9].repeat(TERMS));
    code.push(0x70);
    assert_eq!(count(&program, &code), 1);
}
