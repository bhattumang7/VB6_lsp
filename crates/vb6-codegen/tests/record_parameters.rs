//! Record parameters, records passed to procedures, and record layout.

mod common;

use common::{bytes, lower};
use vb6_codegen::lower::LowerErrorKind;

/// The code of the first procedure of `body` in `Sub S(p As T)`.
#[track_caller]
fn check(body: &str, expected: &str) {
    let source = format!(
        "Type T\na As Integer\nb As Long\nc As Double\nd As String\ne As Byte\n\
         f As Byte\nv As Variant\nEnd Type\n\
         Sub S(p As T)\nDim n As Long, i As Integer, y As Double, s As String\n{body}\n\
         End Sub\nSub G(r As T)\nEnd Sub\nSub H(x As Long)\nEnd Sub\n"
    );
    let lowered = lower(&source);
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(expected), "{body}");
}

/// A field of a record parameter is reached from the address in the
/// parameter's slot, at the field's place within the record.
#[test]
fn fields_are_read_through_the_parameter() {
    check("i = p.a", "93 0c 00 00 00 70 76 ff 14");
    check("n = p.b", "94 0c 00 04 00 71 78 ff 14");
    check("y = p.c", "97 0c 00 08 00 74 6c ff 14");
    check("s = p.d", "94 0c 00 10 00 43 68 ff 14");
    check("i = p.e", "fd d0 0c 00 14 00 fc 14 70 76 ff 14");
    check("i = p.f", "fd d0 0c 00 15 00 fc 14 70 76 ff 14");
}

#[test]
fn fields_are_stored_through_the_parameter() {
    check("p.a = i", "6b 76 ff 98 0c 00 00 00 14");
    check("p.b = n", "6c 78 ff 99 0c 00 04 00 14");
    check("p.c = y", "6f 6c ff 9c 0c 00 08 00 14");
    check("p.d = s", "6c 68 ff 54 0c 00 10 00 14");
    check("p.f = 2", "f4 02 fc 0d fd e0 0c 00 15 00 14");
    check("p.v = n", "6c 78 ff fd 69 58 ff fd e6 0c 00 18 00 14");
}

/// A record parameter is passed on as the address it holds, a field of it as
/// the address within the record.
#[test]
fn a_record_parameter_and_its_field_are_passed_by_address() {
    check("G p", "6c 0c 00 0a 00 00 04 00 14");
    check("Call G(p)", "6c 0c 00 0a 00 00 04 00 14");
    check("H p.b", "07 0c 00 04 00 0a 00 00 04 00 14");
}

#[test]
fn a_record_local_is_passed_by_the_address_of_its_first_field() {
    check("Dim t As T\nG t", "04 40 ff 0a 00 00 04 00 14");
}

/// The members of a record in the frame are where they are in any record: a
/// `Byte` takes one byte.
#[test]
fn byte_fields_of_a_local_record_are_one_byte_apart() {
    check("Dim t As T\nt.e = 1\nt.f = 2", "f4 01 fc 0d fc f0 54 ff f4 02 fc 0d fc f0 55 ff 14");
}

/// The second parameter's address is in the second slot, and a record field
/// adds to a local of the same record type.
#[test]
fn each_record_parameter_has_its_own_slot() {
    let lowered = lower(
        "Type T\na As Long\nb As Long\nEnd Type\n\
         Sub S(x As Long, p As T, q As T)\nq.b = p.a\nEnd Sub\n",
    );
    assert_eq!(
        lowered.module().procs[0].code.to_vec(),
        bytes("94 10 00 00 00 99 14 00 04 00 14")
    );
}

#[test]
fn what_is_not_a_record_variable_of_the_type_is_refused() {
    for (body, error) in [
        ("Dim u As U\nG u", LowerErrorKind::UnsupportedType),
        ("G (p)", LowerErrorKind::UnsupportedNode),
        ("Dim t As T\nt = p", LowerErrorKind::UnsupportedType),
    ] {
        let source = format!(
            "Type T\na As Long\nEnd Type\nType U\na As Long\nEnd Type\n\
             Sub S(p As T)\n{body}\nEnd Sub\nSub G(r As T)\nEnd Sub\n"
        );
        assert_eq!(lower(&source).result.err(), Some(error), "{body}");
    }
}

#[test]
fn a_module_record_is_passed_by_address() {
    let lowered = lower(
        "Type T\na As Long\nEnd Type\nDim m As T\nSub S()\nG m\nEnd Sub\nSub G(r As T)\nEnd Sub\n",
    );
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes("07 08 00 00 00 0a 00 00 04 00 14"));
}

#[test]
fn a_member_starts_on_its_own_alignment_which_is_at_most_four() {
    // A record of bytes aligns as a byte, and a `Double` on four bytes.
    let lowered = lower(
        "Type I\nx As Byte\ny As Byte\nEnd Type\n\
         Type T\na As Byte\nn As I\nc As Byte\nd As Double\nEnd Type\n\
         Sub S(p As T)\nDim y As Double, i As Integer\ni = p.c\ny = p.d\nEnd Sub\n",
    );
    assert_eq!(
        lowered.module().procs[0].code.to_vec(),
        bytes("fd d0 0c 00 03 00 fc 14 70 72 ff 97 0c 00 04 00 74 74 ff 14")
    );
}
