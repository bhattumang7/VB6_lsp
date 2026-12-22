//! `Function` and `Property Get`: the result variable, leaving the procedure,
//! and calling it.

mod common;

use common::{bytes, lower};
use vb6_codegen::{FrameInfo, FrameVariable, LowerErrorKind, ProcedureFrame};
use vb6_sema::sema::VbaType;

fn result_variable(sym_id: u32, offset: i16, vba_type: VbaType) -> FrameVariable {
    FrameVariable {
        local_idx: 0,
        sym_id,
        offset,
        vba_type,
        fixed_string_len: None,
        array_dims: None,
        is_new: false,
    }
}

fn frame(result: FrameVariable, parameters_end: i16) -> FrameInfo {
    FrameInfo {
        parameters_end,
        frame_low: result.offset,
        result: Some(result),
        locals: Vec::new(),
        temporaries: Vec::new(),
        line_labels: Vec::new(),
        wide_operands: Vec::new(),
    }
}

/// Each result type with its place in the frame, the end of the parameters and
/// the instruction leaving the procedure.
fn result_types() -> Vec<(&'static str, VbaType, i16, i16, &'static str)> {
    vec![
        ("Byte", VbaType::Byte, -134, 12, "fc cc"),
        ("Integer", VbaType::Integer, -134, 12, "15"),
        ("Boolean", VbaType::Boolean, -134, 12, "15"),
        ("Long", VbaType::Long, -136, 12, "14"),
        ("Single", VbaType::Single, -136, 12, "16"),
        ("Double", VbaType::Double, -140, 12, "17"),
        ("Date", VbaType::Date, -140, 12, "17"),
        ("Currency", VbaType::Currency, -140, 12, "18"),
        ("Variant", VbaType::Variant, -148, 16, "fd 95 10 00"),
        ("String", VbaType::String, -136, 12, "14"),
        ("Object", VbaType::Object, -136, 12, "14"),
        ("Long()", VbaType::Array(Box::new(VbaType::Long)), -136, 12, "14"),
    ]
}

#[test]
fn each_result_type_has_its_slot_and_exit() {
    for (name, vba_type, offset, parameters_end, exit) in result_types() {
        let mut lowered =
            lower(&format!("Function F() As {name}\nExit Function\nEnd Function\n"));
        let f = lowered.name("F");
        let module = lowered.module();
        assert_eq!(module.procs[0].code, bytes(&format!("{exit} {exit}")), "{name}");
        let expected = frame(result_variable(f, offset, vba_type), parameters_end);
        assert_eq!(module.frames, [ProcedureFrame::Laid(expected)], "{name}");
    }
}

#[test]
fn property_get_leaves_like_a_function_and_let_like_a_sub() {
    let lowered = lower(
        "Property Get P() As Integer\nExit Property\nEnd Property\n\
         Property Let P(ByVal v As Integer)\nExit Property\nEnd Property\n",
    );
    let procs = &lowered.module().procs;
    assert_eq!(procs[0].code, bytes("15 15"));
    assert_eq!(procs[1].code, bytes("14 14"));
}

#[test]
fn a_hidden_result_pointer_precedes_the_parameters() {
    let mut lowered =
        lower("Function F(x As Long, ByVal y As Long) As Variant\nx = y\nEnd Function\n");
    let f = lowered.name("F");
    let module = lowered.module();
    // y is at 0x14 and x at 0x10, after the result pointer at 0x0c.
    assert_eq!(module.procs[0].code, bytes("6c 14 00 85 10 00 fd 95 10 00"));
    let expected = frame(result_variable(f, -148, VbaType::Variant), 0x18);
    assert_eq!(module.frames, [ProcedureFrame::Laid(expected)]);
}

#[test]
fn assigning_to_the_name_stores_the_result() {
    let lowered = lower("Function F() As Integer\nF = 1\nEnd Function\n");
    assert_eq!(lowered.module().procs[0].code, bytes("f4 01 70 7a ff 15"));
}

#[test]
fn calling_the_own_name_recurses() {
    let lowered = lower("Function F(ByVal x As Long) As Long\nF = F(x) + F\nEnd Function\n");
    assert_eq!(
        lowered.module().procs[0].code,
        bytes("6c 0c 00 5e 00 00 04 00 6c 78 ff aa 71 78 ff 14")
    );
}

/// `Sub S` with `body` calling `Function F() As result`.
fn caller(result: &str, body: &str) -> common::Lowered {
    lower(&format!("Sub S()\n{body}\nEnd Sub\nFunction F() As {result}\nEnd Function\n"))
}

#[test]
fn the_call_instruction_follows_the_result_type() {
    for (name, call, store) in [
        ("Byte", "fe 20", "fc f0 7a ff"),
        ("Integer", "0b", "70 7a ff"),
        ("Boolean", "0b", "70 7a ff"),
        ("Long", "5e", "71 78 ff"),
        ("Single", "0a", "73 78 ff"),
        ("Double", "0a", "74 74 ff"),
        ("Date", "0a", "74 74 ff"),
        ("Currency", "0c", "72 74 ff"),
        // A returned string is moved into the variable.
        ("String", "0b", "31 78 ff"),
    ] {
        let lowered = caller(name, &format!("Dim n As {name}\nn = F()"));
        assert_eq!(
            lowered.module().procs[0].code,
            bytes(&format!("{call} 00 00 00 00 {store} 14")),
            "{name}"
        );
    }
}

#[test]
fn a_discarded_result_is_called_like_a_sub() {
    for name in ["Byte", "Integer", "Long", "Single", "Double", "Date", "Currency"] {
        for statement in ["F", "Call F"] {
            let lowered = caller(name, statement);
            assert_eq!(
                lowered.module().procs[0].code,
                bytes("0a 00 00 00 00 14"),
                "{name} {statement}"
            );
        }
    }
}

#[test]
fn a_result_of_another_type_is_converted() {
    let lowered = caller("Double", "Dim n As Long\nn = F()");
    assert_eq!(lowered.module().procs[0].code, bytes("0a 00 00 00 00 e8 71 78 ff 14"));
    let lowered = caller("Integer", "Dim n As Long\nn = F()");
    assert_eq!(lowered.module().procs[0].code, bytes("0b 00 00 00 00 e7 71 78 ff 14"));
}

#[test]
fn a_floating_point_result_stays_on_the_fpu_for_arithmetic() {
    let lowered = caller("Double", "Dim d As Double\nd = F() + 1.5");
    assert_eq!(
        lowered.module().procs[0].code,
        bytes("0a 00 00 00 00 fa 00 00 00 00 00 00 f8 3f ab 74 74 ff 14")
    );
}

#[test]
fn floating_point_arguments_are_taken_off_the_fpu() {
    let source = |argument: &str| {
        format!(
            "Sub S(ByVal a As Double)\nDim d As Double\nS {argument}\nEnd Sub\n\
             Function F() As Double\nEnd Function\n"
        )
    };
    for (argument, code) in [
        ("d", "6d 74 ff 0a 00 00 08 00 14"),
        ("d + d", "6f 74 ff 6f 74 ff ab 39 0a 00 00 08 00 14"),
        ("-d", "6f 74 ff b9 39 0a 00 00 08 00 14"),
        ("F()", "0a 00 00 00 00 39 0a 01 00 08 00 14"),
        ("F", "0a 00 00 00 00 39 0a 01 00 08 00 14"),
        // A literal is pushed straight onto the stack.
        ("1.5", "f6 00 00 00 00 00 00 f8 3f 0a 00 00 08 00 14"),
    ] {
        let lowered = lower(&source(argument));
        assert_eq!(lowered.module().procs[0].code, bytes(code), "{argument}");
    }
}

#[test]
fn converted_arguments_are_taken_off_the_fpu() {
    let source = |parameter: &str, declared: &str, argument: &str| {
        format!("Sub S(ByVal a As {parameter})\nDim v As {declared}\nS {argument}\nEnd Sub\n")
    };
    for (parameter, declared, argument, code) in [
        ("Double", "Long", "v", "6c 78 ff ec 39 0a 00 00 08 00 14"),
        ("Double", "Single", "v", "6e 78 ff 39 0a 00 00 08 00 14"),
        ("Single", "Single", "v * v", "6e 78 ff 6e 78 ff b3 37 0a 00 00 04 00 14"),
        ("Date", "Date", "v + 1", "6f 74 ff f4 01 eb ab f2 39 0a 00 00 08 00 14"),
        // A conversion to a whole number leaves it on the stack.
        ("Long", "Double", "v + v", "6f 74 ff 6f 74 ff ab e8 0a 00 00 04 00 14"),
    ] {
        let lowered = lower(&source(parameter, declared, argument));
        assert_eq!(
            lowered.module().procs[0].code,
            bytes(code),
            "{parameter} {declared} {argument}"
        );
    }
}

#[test]
fn a_name_without_parentheses_calls_the_function() {
    for (body, code) in [
        ("Dim n As Long\nn = F", "5e 00 00 00 00 71 78 ff 14"),
        ("Dim n As Long\nn = F + 1", "5e 00 00 00 00 f5 01 00 00 00 aa 71 78 ff 14"),
        ("Dim n As Double\nn = F", "5e 00 00 00 00 ec 74 74 ff 14"),
    ] {
        let lowered = caller("Long", body);
        assert_eq!(lowered.module().procs[0].code, bytes(code), "{body}");
    }
    let lowered = lower(
        "Sub S()\nDim n As Long\nn = P\nEnd Sub\nProperty Get P() As Long\nEnd Property\n",
    );
    assert_eq!(lowered.module().procs[0].code, bytes("5e 00 00 00 00 71 78 ff 14"));
}

#[test]
fn results_needing_a_temporary_are_refused() {
    let refused = [
        ("String", "F"),
        ("Object", "F"),
        ("Long()", "F"),
    ];
    for (name, body) in refused {
        let lowered = caller(name, body);
        assert_eq!(lowered.result, Err(LowerErrorKind::UnsupportedType), "{name} {body}");
    }
}

/// A returned `String` that is joined is kept in a temporary, then released.
#[test]
fn a_returned_string_is_joined_from_a_temporary() {
    let lowered = caller("String", "Dim n As String\nn = F() & n");
    assert_eq!(
        lowered.module().procs[0].code,
        bytes("0b 00 00 00 00 23 74 ff 6c 78 ff 2a 31 78 ff 2f 74 ff 14")
    );
}

/// A `Variant` result is written to a temporary whose address is pushed after
/// the arguments. The call leaves nothing, and the temporary is read in its
/// place.
#[test]
fn a_variant_result_is_taken_from_a_temporary() {
    for (body, code) in [
        // Assigned to a `Variant`, the temporary is moved in.
        ("Dim v As Variant\nv = F()", "04 5c ff 0a 00 00 04 00 04 5c ff fc f6 6c ff 14"),
        ("Dim v As Variant\nv = F", "04 5c ff 0a 00 00 04 00 04 5c ff fc f6 6c ff 14"),
        // Converted, it is released after the statement.
        ("Dim n As Long\nn = F()", "04 68 ff 0a 00 00 04 00 04 68 ff fc 22 71 78 ff 35 68 ff 14"),
        ("Dim d As Double\nd = F", "04 64 ff 0a 00 00 04 00 04 64 ff 42 74 74 ff 35 64 ff 14"),
        ("Dim s As String\ns = F()", "04 68 ff 0a 00 00 04 00 04 68 ff 60 31 78 ff 35 68 ff 14"),
        // Discarded, it is released at once.
        ("F", "04 6c ff 0a 00 00 04 00 35 6c ff 14"),
        ("Call F", "04 6c ff 0a 00 00 04 00 35 6c ff 14"),
        // The next statement takes the same temporary.
        (
            "Dim v As Variant\nv = F()\nv = F()",
            "04 5c ff 0a 00 00 04 00 04 5c ff fc f6 6c ff \
             04 5c ff 0a 00 00 04 00 04 5c ff fc f6 6c ff 14",
        ),
    ] {
        let lowered = caller("Variant", body);
        assert_eq!(lowered.module().procs[0].code, bytes(code), "{body}");
    }
}

#[test]
fn a_variant_result_is_an_operand_of_variant_operators() {
    for (body, code) in [
        (
            "Dim v As Variant\nv = F() + F()",
            "04 5c ff 0a 00 00 04 00 04 5c ff 04 4c ff 0a 00 00 04 00 04 4c ff \
             fb 94 3c ff fc f6 6c ff 36 04 00 5c ff 4c ff 14",
        ),
        (
            "Dim v As Variant, w As Variant\nv = w - F",
            "04 5c ff 04 4c ff 0a 00 00 04 00 04 4c ff fb 9c 3c ff fc f6 6c ff 35 4c ff 14",
        ),
        (
            "Dim v As Variant\nv = F() & 1",
            "04 5c ff 0a 00 00 04 00 04 5c ff 28 4c ff 01 00 fb ef 3c ff fc f6 6c ff \
             35 5c ff 14",
        ),
        (
            "Dim n As Long\nn = F() = 1",
            "04 68 ff 0a 00 00 04 00 04 68 ff 28 58 ff 01 00 5d fb 2f 48 ff fc 22 71 78 ff \
             35 68 ff 14",
        ),
        (
            "Dim n As Long\nn = F() + 1",
            "04 68 ff 0a 00 00 04 00 04 68 ff 28 58 ff 01 00 fb 94 48 ff fc 22 71 78 ff \
             36 04 00 68 ff 48 ff 14",
        ),
    ] {
        let lowered = caller("Variant", body);
        assert_eq!(lowered.module().procs[0].code, bytes(code), "{body}");
    }
}

#[test]
fn a_variant_result_is_stored_into_an_array_element() {
    for (body, code) in [
        (
            "Dim v(3) As Variant\nv(1) = F()",
            "04 50 ff 0a 00 00 04 00 04 50 ff f5 01 00 00 00 04 64 ff 52 35 50 ff 14",
        ),
        (
            "Dim v(3) As String\nv(1) = F()",
            "04 50 ff 0a 00 00 04 00 04 50 ff 60 23 4c ff f5 01 00 00 00 04 64 ff 3b \
             2f 4c ff 35 50 ff 14",
        ),
    ] {
        let lowered = caller("Variant", body);
        assert_eq!(lowered.module().procs[0].code, bytes(code), "{body}");
    }
}

#[test]
fn a_variant_result_pointer_is_pushed_after_the_arguments() {
    let source = |body: &str| {
        format!(
            "Sub S()\n{body}\nEnd Sub\nFunction F(x As Long, ByVal y As Long) As Variant\nEnd Function\n"
        )
    };
    for (body, code) in [
        (
            "Dim a As Long\nDim v As Variant\nv = F(a, a)",
            "6c 78 ff 04 78 ff 04 58 ff 0a 00 00 0c 00 04 58 ff fc f6 68 ff 14",
        ),
        (
            "Dim a As Long\nF a, 2",
            "f5 02 00 00 00 04 78 ff 04 68 ff 0a 00 00 0c 00 35 68 ff 14",
        ),
    ] {
        let lowered = lower(&source(body));
        assert_eq!(lowered.module().procs[0].code, bytes(code), "{body}");
    }
}

/// A `ByRef` argument of another type than its parameter is passed through a
/// copy or a wrapper.
#[test]
fn a_reference_to_a_variable_of_another_type_is_refused() {
    for (parameter, declared) in [
        ("Long", "Integer"),
        ("Variant", "Long"),
        ("String", "String * 4"),
    ] {
        let lowered = lower(&format!(
            "Sub S()\nDim a As {declared}\nT a\nEnd Sub\nSub T(x As {parameter})\nEnd Sub\n"
        ));
        assert_eq!(
            lowered.result,
            Err(LowerErrorKind::UnsupportedNode),
            "{parameter} {declared}"
        );
    }
}

#[test]
fn a_variant_result_that_would_be_released_elsewhere_is_refused() {
    for body in ["If F() Then\nEnd If", "Dim n As Long\nn = CLng(F())"] {
        let lowered = caller("Variant", body);
        assert_eq!(lowered.result, Err(LowerErrorKind::UnsupportedType), "{body}");
    }
}

/// A record result is not implemented, whether or not a class has its name.
#[test]
fn a_record_result_is_refused() {
    let source = "Private Type Pair\na As Long\nEnd Type\nSub S()\nEnd Sub\n\
                  Function F() As Pair\nEnd Function\n";
    assert_eq!(lower(source).result.err(), Some(LowerErrorKind::UnsupportedType));
}
