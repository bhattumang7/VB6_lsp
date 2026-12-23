//! `For Each` over arrays, `Variant`s and objects: the instructions, what is
//! pushed for them and the temporaries each loop holds.

mod common;

use common::{bytes, lower};
use vb6_codegen::{LowerErrorKind, ProcedureFrame, TemporaryKind, TemporaryList};

fn held(kind: TemporaryKind, offsets: &[i16]) -> TemporaryList {
    TemporaryList { kind, held: true, offsets: offsets.to_vec() }
}

/// The first procedure's code, frame low and temporaries.
fn compiled(source: &str) -> (Vec<u8>, i16, Vec<TemporaryList>) {
    let lowered = lower(source);
    let module = lowered.module();
    let ProcedureFrame::Laid(info) = &module.frames[0] else {
        panic!("{:?}", module.frames[0]);
    };
    (module.procs[0].code.to_vec(), info.frame_low, info.temporaries.clone())
}

#[track_caller]
fn check(body: &str, code: &str, low: i16, lists: &[TemporaryList]) {
    let source = format!("Sub S()\n{body}\nEnd Sub\n");
    assert_eq!(compiled(&source), (bytes(code), low, lists.to_vec()), "{body}");
}

#[track_caller]
fn check_module(source: &str, code: &str) {
    assert_eq!(compiled(source).0, bytes(code), "{source}");
}

#[test]
fn an_array_loop_names_the_element_type_on_entry_and_on_next() {
    for (element, var_type) in [
        ("Integer", "02"),
        ("Long", "03"),
        ("Single", "04"),
        ("Double", "05"),
        ("Currency", "06"),
        ("Date", "07"),
        ("String", "08"),
        ("Object", "09"),
        ("Boolean", "0b"),
        ("Variant", "0c"),
        ("Byte", "11"),
    ] {
        let source = format!("Sub S()\nDim v, a() As {element}\nFor Each v In a\nNext\nEnd Sub\n");
        let code = format!(
            "6c 68 ff 04 6c ff fe 76 60 ff {var_type} 00 19 00 \
             04 6c ff fe 77 60 ff {var_type} 00 0e 00 14"
        );
        assert_eq!(
            compiled(&source),
            (bytes(&code), -160, vec![held(TemporaryKind::Long, &[-156, -160])]),
            "{element}"
        );
    }
}

#[test]
fn a_fixed_array_is_walked_the_same_way() {
    check(
        "Dim v, a(1) As Byte\nFor Each v In a\nNext",
        "04 54 ff 04 6c ff fe 76 48 ff 11 00 19 00 04 6c ff fe 77 48 ff 11 00 0e 00 14",
        -184,
        &[held(TemporaryKind::Long, &[-180, -184])],
    );
}

#[test]
fn an_array_parameter_gives_the_array_its_variable_holds() {
    check_module(
        "Sub S(a() As Long)\nDim v\nFor Each v In a\nNext\nEnd Sub\n",
        "80 0c 00 04 6c ff fe 76 64 ff 03 00 19 00 04 6c ff fe 77 64 ff 03 00 0e 00 14",
    );
}

/// A module's dynamic array holds a reference to the array, which is loaded; a
/// fixed one is the array itself, so its address is pushed.
#[test]
fn an_array_of_the_module_is_walked() {
    for (declaration, array) in [("a() As Long", "94 08 00 00 00"), ("a(3) As Long", "07 08 00 04 00")] {
        check_module(
            &format!("Dim {declaration}\nSub S()\nDim v\nFor Each v In a\nNext\nEnd Sub\n"),
            &format!(
                "{array} 04 6c ff fe 76 64 ff 03 00 1b 00 \
                 04 6c ff fe 77 64 ff 03 00 10 00 14"
            ),
        );
    }
}

#[test]
fn a_module_level_control_variable() {
    check_module(
        "Dim m\nSub S()\nDim a() As Long\nFor Each m In a\nNext\nEnd Sub\n",
        "6c 78 ff 07 08 00 00 00 fe 76 70 ff 03 00 1d 00 \
         07 08 00 00 00 fe 77 70 ff 03 00 10 00 14",
    );
}

#[test]
fn exit_for_leaves_an_array_loop() {
    check(
        "Dim v, a() As String\nFor Each v In a\nExit For\nNext",
        "6c 68 ff 04 6c ff fe 76 60 ff 08 00 1f 00 fd ce 60 ff 1f 00 \
         04 6c ff fe 77 60 ff 08 00 0e 00 14",
        -160,
        &[held(TemporaryKind::Long, &[-156, -160])],
    );
}

#[test]
fn nested_loops_hold_their_own_temporaries() {
    check(
        "Dim v, w, a() As Long, b() As Long\nFor Each v In a\nFor Each w In b\nNext\nNext",
        "6c 58 ff 04 6c ff fe 76 4c ff 03 00 32 00 \
         6c 54 ff 04 5c ff fe 76 44 ff 03 00 27 00 \
         04 5c ff fe 77 44 ff 03 00 1c 00 \
         04 6c ff fe 77 4c ff 03 00 0e 00 14",
        -188,
        &[held(TemporaryKind::Long, &[-176, -180, -184, -188])],
    );
}

#[test]
fn a_variant_group_with_a_variant_control_variable() {
    check(
        "Dim v, c\nFor Each v In c\nExit For\nNext",
        "04 5c ff 04 6c ff fe 89 4c ff 1b 00 fd cf 4c ff 1b 00 04 6c ff fe 8c 4c ff 0c 00 14",
        -180,
        &[held(TemporaryKind::Object, &[-168]), held(TemporaryKind::Long, &[-172, -176, -180])],
    );
}

#[test]
fn an_object_variable_group_is_pushed_without_a_copy() {
    check(
        "Dim v, c As Object\nFor Each v In c\nExit For\nNext",
        "6c 68 ff 04 6c ff fe 72 64 ff 1b 00 fd cb 64 ff 1b 00 04 6c ff fe 73 64 ff 0c 00 14",
        -156,
        &[held(TemporaryKind::Object, &[-156])],
    );
}

#[test]
fn an_object_parameter_group_is_pushed_without_a_copy() {
    check_module(
        "Sub S(ByVal c As Object)\nDim v\nFor Each v In c\nNext\nEnd Sub\n",
        "6c 0c 00 04 6c ff fe 72 68 ff 15 00 04 6c ff fe 73 68 ff 0c 00 14",
    );
}

#[test]
fn an_object_control_variable_over_an_object() {
    check(
        "Dim v As Object, c As Object\nFor Each v In c\nExit For\nNext",
        "6c 74 ff 04 78 ff fe 74 70 ff 1b 00 fd cc 70 ff 1b 00 04 78 ff fe 75 70 ff 0c 00 14",
        -144,
        &[held(TemporaryKind::Object, &[-144])],
    );
}

#[test]
fn an_object_control_variable_over_a_variant() {
    check(
        "Dim v As Object, c\nFor Each v In c\nExit For\nNext",
        "04 68 ff fc 34 04 78 ff fe 74 64 ff 1d 00 fd cc 64 ff 1d 00 \
         04 78 ff fe 75 64 ff 0e 00 14",
        -156,
        &[held(TemporaryKind::Object, &[-156])],
    );
}

#[test]
fn a_byval_variant_group_and_a_byref_control_variable() {
    check_module(
        "Sub S(ByVal o As Variant, v As Variant)\nFor Each v In o\nNext\nEnd Sub\n",
        "04 0c 00 6c 1c 00 fe 89 6c ff 15 00 6c 1c 00 fe 8c 6c ff 0c 00 14",
    );
}

#[test]
fn exit_for_leaves_the_innermost_for_of_either_kind() {
    check(
        "Dim v, c, i As Integer\nFor Each v In c\nFor i = 1 To 2\nExit For\nNext\nExit For\nNext",
        "04 5c ff 04 6c ff fe 89 48 ff 33 00 \
         f4 01 04 5a ff f4 02 fe 63 44 ff 24 00 1e 24 00 04 5a ff 64 44 ff 19 00 \
         fd cf 48 ff 33 00 04 6c ff fe 8c 48 ff 0c 00 14",
        -188,
        &[
            held(TemporaryKind::Object, &[-172]),
            held(TemporaryKind::Short, &[-186, -188]),
            held(TemporaryKind::Long, &[-176, -180, -184]),
        ],
    );
    check(
        "Dim v, a() As Long, i As Integer\nFor i = 1 To 2\nFor Each v In a\nExit For\nNext\nNext",
        "f4 01 04 66 ff f4 02 fe 63 62 ff 34 00 \
         6c 68 ff 04 6c ff fe 76 58 ff 03 00 2c 00 fd ce 58 ff 2c 00 04 6c ff fe 77 58 ff 03 00 1b 00 \
         04 66 ff 64 62 ff 0d 00 14",
        -168,
        &[held(TemporaryKind::Short, &[-156, -158]), held(TemporaryKind::Long, &[-164, -168])],
    );
}

#[test]
fn exit_do_passes_over_a_for_each_to_its_do() {
    check(
        "Dim v, c\nDo\nFor Each v In c\nExit Do\nNext\nLoop",
        "04 5c ff 04 6c ff fe 89 4c ff 18 00 1e 1b 00 04 6c ff fe 8c 4c ff 0c 00 1e 00 00 14",
        -180,
        &[held(TemporaryKind::Object, &[-168]), held(TemporaryKind::Long, &[-172, -176, -180])],
    );
}

#[test]
fn leaving_the_procedure_inside_a_loop_is_a_plain_exit() {
    check(
        "Dim v, c\nFor Each v In c\nExit Sub\nNext",
        "04 5c ff 04 6c ff fe 89 4c ff 16 00 14 04 6c ff fe 8c 4c ff 0c 00 14",
        -180,
        &[held(TemporaryKind::Object, &[-168]), held(TemporaryKind::Long, &[-172, -176, -180])],
    );
}

#[test]
fn unsupported_loops_are_refused() {
    for (source, error) in [
        // A `ByRef` `Variant` group.
        ("Sub S(o As Variant)\nDim v\nFor Each v In o\nNext\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        // A group that is not a variable.
        ("Sub S()\nDim v\nFor Each v In Array(1)\nNext\nEnd Sub\n", LowerErrorKind::UnsupportedNode),
        ("Sub S()\nDim v As Long, c\nFor Each v In c\nNext\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Sub S()\nDim v As Object, a() As Long\nFor Each v In a\nNext\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Sub S()\nDim v, c As Long\nFor Each v In c\nNext\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        (
            "Private Type T\nX As Long\nEnd Type\nSub S()\nDim v, a() As T\nFor Each v In a\nNext\nEnd Sub\n",
            LowerErrorKind::UnsupportedType,
        ),
        ("Sub S()\nStatic v\nDim c\nFor Each v In c\nNext\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        // Arrays of fixed-length strings.
        ("Dim a(3) As String * 4\nSub S()\nDim v\nFor Each v In a\nNext\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Dim a() As String * 100\nSub S()\nDim v\nFor Each v In a\nNext\nEnd Sub\n", LowerErrorKind::UnsupportedType),
    ] {
        assert_eq!(lower(source).result.expect_err(source), error, "{source}");
    }
}
