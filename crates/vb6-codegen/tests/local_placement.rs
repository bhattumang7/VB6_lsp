//! A local takes its place in the frame when its declaration is reached, so it
//! lies below the temporaries of the statements before it.

mod common;

use common::{bytes, lower};
use vb6_codegen::{LowerErrorKind, ProcedureFrame, TemporaryKind, TemporaryList};

fn held(offsets: &[i16]) -> TemporaryList {
    TemporaryList { kind: TemporaryKind::Short, held: true, offsets: offsets.to_vec() }
}

/// The first procedure's code, frame low, local offsets and temporaries.
fn compiled(body: &str) -> (Vec<u8>, i16, Vec<i16>, Vec<TemporaryList>) {
    let lowered = lower(&format!("Sub S()\n{body}\nEnd Sub\n"));
    let module = lowered.module();
    let ProcedureFrame::Laid(info) = &module.frames[0] else {
        panic!("{:?}", module.frames[0]);
    };
    (
        module.procs[0].code.to_vec(),
        info.frame_low,
        info.locals.iter().map(|local| local.offset).collect(),
        info.temporaries.clone(),
    )
}

#[test]
fn a_dim_after_a_loop_lies_below_the_loops_temporaries() {
    assert_eq!(
        compiled("Dim i As Integer\nFor i = 1 To 2\nNext\nDim j As Integer\nj = i"),
        (
            bytes("f4 01 04 7a ff f4 02 fe 63 76 ff 15 00 04 7a ff 64 76 ff 0d 00 6b 7a ff 70 74 ff 14"),
            -140,
            vec![-134, -140],
            vec![held(&[-136, -138])],
        )
    );
}

#[test]
fn a_dim_inside_a_loop_body_follows_the_loops_temporaries() {
    assert_eq!(
        compiled("Dim i As Integer\nFor i = 1 To 2\nDim j As Integer\nNext"),
        (
            bytes("f4 01 04 7a ff f4 02 fe 63 76 ff 15 00 04 7a ff 64 76 ff 0d 00 14"),
            -140,
            vec![-134, -140],
            vec![held(&[-136, -138])],
        )
    );
}

#[test]
fn an_array_declared_by_its_redim_is_refused() {
    let lowered = lower("Sub S()\nReDim a(3) As Long\nEnd Sub\n");
    assert_eq!(lowered.result.expect_err("refused"), LowerErrorKind::UnsupportedNode);
}

#[test]
fn a_variable_read_before_its_declaration_is_refused() {
    let lowered = lower("Sub S()\nDim j As Long\nj = k\nDim k As Long\nEnd Sub\n");
    assert_eq!(lowered.result.expect_err("refused"), LowerErrorKind::UnsupportedNode);
}

#[test]
fn a_fixed_array_of_objects_leaves_room_for_the_interface_id() {
    // The descriptor of a one-dimensional array is 24 bytes; 16 more lie below
    // it for objects, 4 for other elements.
    let (_, frame, ..) = compiled("Dim a(1) As Object\nDim j As Long");
    assert_eq!(frame, -176);
    let (_, frame, ..) = compiled("Dim a(1) As Long\nDim j As Long");
    assert_eq!(frame, -164);
}
