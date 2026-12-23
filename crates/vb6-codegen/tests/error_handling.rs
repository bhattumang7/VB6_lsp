//! `On Error`, `Resume` and `Error` statements, over the whole procedure code.

mod common;

use common::{bytes, lower};

fn code(body: &str) -> Vec<u8> {
    let source = format!("Sub S()\n{body}\nEnd Sub\n");
    lower(&source).module().procs[0].code.clone()
}

#[test]
fn on_error_goto_minus_one_clears_and_goto_zero_disables() {
    assert_eq!(
        code("Dim l As Long\nOn Error GoTo -1\nl = 1\nOn Error GoTo 0"),
        bytes("4b 00 00 f5 01 00 00 00 71 78 ff 4b fe ff 14")
    );
}

#[test]
fn every_resume_form_without_a_label() {
    assert_eq!(
        code("Resume 0\nResume\nResume Next"),
        bytes("00 02 00 06 fd 0c fe ff 00 06 fd 0c fe ff 00 06 fd 0c ff ff 00 00 14")
    );
}

#[test]
fn resume_zero_is_a_retry_even_beside_a_line_numbered_zero() {
    assert_eq!(code("0:\nResume 0"), bytes("00 02 00 06 fd 0c fe ff 00 00 14"));
}

#[test]
fn handler_and_resume_labels_are_offsets_in_the_procedure() {
    assert_eq!(
        code("Dim l As Long\nOn Error GoTo H\nl = 1\nExit Sub\nH:\nResume H"),
        bytes("00 02 00 05 4b 14 00 00 0a f5 01 00 00 00 71 78 ff 00 03 14 00 06 fd 0c 14 00 00 00 14")
    );
}

#[test]
fn on_error_resume_next_and_the_error_statement() {
    assert_eq!(
        code("Dim l As Long\nOn Error Resume Next\nError 5\nError l"),
        bytes("00 02 00 05 4b ff ff 00 08 f5 05 00 00 00 45 00 06 6c 78 ff 45 00 00 14")
    );
}
