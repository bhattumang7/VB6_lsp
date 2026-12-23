//! A `Variant` field of a record used where a `Variant` variable can be.

mod common;

use common::lower;

/// The first procedure's code with `body`, `X` standing for the operand: a
/// local `Variant` or a `Variant` field of a local record.
fn code(body: &str, operand: &str) -> Vec<u8> {
    let body = body.replace('X', operand);
    let source = format!(
        "Type T\na As Long\nv As Variant\nEnd Type\nSub S()\n\
         Dim r As T, v As Variant, w As Variant, n As Long, s As String\n{body}\n\
         End Sub\nSub H(ByVal x As Variant)\nEnd Sub\n"
    );
    let lowered = lower(&source);
    lowered.module().procs[0].code.to_vec()
}

/// `{}` stands for the operand's address in the frame: the variable is at
/// `58 ff`, the field at `6c ff`.
#[track_caller]
fn same_as_a_variable(body: &str, expected: &str) {
    for (operand, offset) in [("v", "58 ff"), ("r.v", "6c ff")] {
        let expected = common::bytes(&expected.replace("{}", offset));
        assert_eq!(code(body, operand), expected, "{body} with {operand}");
    }
}

#[test]
fn a_variant_field_is_copied_as_a_variable_is() {
    same_as_a_variable("w = X", "04 {} fd 00 48 ff 14");
    same_as_a_variable("X = X", "04 {} fd 00 {} 14");
}

#[test]
fn a_variant_field_is_an_operand_by_its_address() {
    same_as_a_variable(
        "n = X + 1",
        "04 {} 28 30 ff 01 00 fb 94 20 ff fc 22 71 44 ff 35 20 ff 14",
    );
    same_as_a_variable(
        "w = X & s",
        "04 {} 6c 40 ff 46 30 ff fb ef 20 ff fc f6 48 ff 14",
    );
    same_as_a_variable("w = X + w", "04 {} 04 48 ff fb 94 30 ff fc f6 48 ff 14");
    same_as_a_variable("w = X * X", "04 {} 04 {} fb b4 30 ff fc f6 48 ff 14");
}

#[test]
fn a_variant_field_in_a_condition() {
    same_as_a_variable(
        "If X = 1 Then n = 1",
        "04 {} 28 30 ff 01 00 5d fb 33 1c 16 00 f5 01 00 00 00 71 44 ff 14",
    );
    same_as_a_variable(
        "If X Then n = 1",
        "04 {} ff 1b 1c 10 00 f5 01 00 00 00 71 44 ff 14",
    );
    same_as_a_variable(
        "If X = \"a\" Then n = 1",
        "04 {} 3a 30 ff 00 00 5d fb 33 1c 16 00 f5 01 00 00 00 71 44 ff 14",
    );
    same_as_a_variable(
        "If s = X Then n = 1",
        "6c 40 ff 46 30 ff 5d 04 {} fb 33 1c 17 00 f5 01 00 00 00 71 44 ff 14",
    );
}

#[test]
fn a_variant_field_is_passed_by_value_as_a_variable_is() {
    same_as_a_variable("H X", "fc ed {} 0a 00 00 10 00 14");
}

#[test]
fn a_variant_field_is_the_string_of_a_case_value() {
    same_as_a_variable(
        "Select Case s\nCase X\nEnd Select",
        "6c 40 ff 43 3c ff 6c 3c ff 04 {} fc 02 23 38 ff fb 30 2f 38 ff 1c 19 00 14",
    );
}

/// A record reached through a parameter, or held by the module, gives the
/// field's address from there.
#[test]
fn a_variant_field_of_a_parameter_or_module_record_is_an_operand_from_there() {
    let source = "Type T\na As Long\nv As Variant\nEnd Type\nDim m As T\n\
                  Sub S(p As T)\nDim w As Variant\nw = p.v\nw = m.v\nEnd Sub\n";
    assert_eq!(
        lower(source).module().procs[0].code.to_vec(),
        common::bytes("07 0c 00 04 00 fd 00 6c ff 07 08 00 04 00 fd 00 6c ff 14")
    );
}

/// The code of `body` among typed locals. `r.v` is at `6c ff`.
fn typed_code(body: &str) -> Vec<u8> {
    let source = format!(
        "Type T\na As Long\nv As Variant\nEnd Type\nSub S()\n\
         Dim r As T, b As Byte, i As Integer, n As Long, g As Single, d As Double, \
         dt As Date, c As Currency, f As Boolean, s As String, k(5) As Long\n{body}\n\
         End Sub\nSub H(ByVal x As Long)\nEnd Sub\n"
    );
    lower(&source).module().procs[0].code.to_vec()
}

#[track_caller]
fn check(cases: &[(&str, &str)]) {
    for (body, expected) in cases {
        assert_eq!(typed_code(body), common::bytes(expected), "{body}");
    }
}

/// A conversion function has its own instruction for a `Variant`, which differs
/// from the one an assignment makes.
#[test]
fn a_conversion_function_of_a_variant_field() {
    check(&[
        ("b = CByte(r.v)", "04 6c ff fc 44 fc f0 66 ff 14"),
        ("i = CInt(r.v)", "04 6c ff fc 45 70 64 ff 14"),
        ("n = CLng(r.v)", "04 6c ff fc 46 71 60 ff 14"),
        ("g = CSng(r.v)", "04 6c ff fc 42 73 5c ff 14"),
        ("d = CDbl(r.v)", "04 6c ff fc 48 74 54 ff 14"),
        ("dt = CDate(r.v)", "04 6c ff fc 4e 74 4c ff 14"),
        ("c = CCur(r.v)", "04 6c ff fc 49 72 44 ff 14"),
        ("f = CBool(r.v)", "04 6c ff fc 4d 70 42 ff 14"),
        ("s = CStr(r.v)", "04 6c ff fc 4b 31 3c ff 14"),
        ("n = CLng((r.v))", "04 6c ff fc 46 71 60 ff 14"),
    ]);
}

#[test]
fn a_variant_field_is_converted_where_a_number_is_passed_or_indexes() {
    check(&[
        ("H r.v", "04 6c ff fc 22 0a 00 00 04 00 14"),
        ("H (r.v)", "04 6c ff fc 22 0a 00 00 04 00 14"),
        ("n = k(r.v)", "04 6c ff fc 22 04 24 ff 9e 71 60 ff 14"),
        ("k(r.v) = 1", "f5 01 00 00 00 04 6c ff fc 22 04 24 ff a3 14"),
    ]);
}

/// A `Variant` item is written from where it is.
#[test]
fn a_variant_field_is_written_to_a_file_by_its_address() {
    check(&[
        ("Print #1, r.v", "04 6c ff f4 01 ff 0e 00 00 0c 00 14"),
        ("Write #1, r.v", "04 6c ff f4 01 ff 0f 00 00 0c 00 14"),
    ]);
}
