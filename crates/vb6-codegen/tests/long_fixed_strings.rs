//! `String * n` variables on both sides of the longest length held in place.

mod common;

use common::lower;
use vb6_codegen::{LowerErrorKind, ProcedureFrame};

/// The lowest frame offset and the size of the module's data.
fn places(source: &str) -> Result<(Option<i16>, u16), LowerErrorKind> {
    let module = lower(source).result?;
    let lowest = module.frames.first().map(|frame| match frame {
        ProcedureFrame::Laid(frame) => frame.frame_low,
        other => panic!("{other:?}"),
    });
    Ok((lowest, module.data.size))
}

#[test]
fn a_variable_of_up_to_64_characters_holds_them() {
    let frame = |declaration: &str| {
        places(&format!("Sub S()\n{declaration}\nEnd Sub\n")).map(|(low, _)| low.expect("S"))
    };
    let empty = frame("").expect("empty");
    assert_eq!(frame("Dim s As String * 64"), Ok(empty - 128));
    assert_eq!(places("Dim s As String * 64\n"), Ok((None, 132)));
}

#[test]
fn a_record_member_holds_its_characters_whatever_the_length() {
    assert_eq!(
        places("Private Type R\ns As String * 65\nEnd Type\nDim r As R\n"),
        Ok((None, 136))
    );
}

#[test]
fn a_longer_variable_is_refused() {
    for length in ["65", "16384", "65000"] {
        for source in [
            format!("Sub S()\nDim s As String * {length}\nEnd Sub\n"),
            format!("Sub S()\nStatic s As String * {length}\nEnd Sub\n"),
            format!("Dim s As String * {length}\n"),
            format!("Dim a(3) As String * {length}\n"),
        ] {
            assert_eq!(places(&source), Err(LowerErrorKind::UnsupportedType), "{source}");
        }
    }
}
