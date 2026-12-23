//! Fields of a module-level record.

mod common;

use common::{bytes, lower};
use vb6_codegen::lower::LowerErrorKind;

/// The code of the first procedure of `body`, where `m` is a module-level
/// record that starts four bytes into the module's data.
#[track_caller]
fn check(body: &str, expected: &str) {
    let source = format!(
        "Type T\na As Integer\nb As Long\nc As Double\nd As String\ne As Byte\n\
         f As Byte\nv As Variant\nEnd Type\n\
         Dim pad As Long\nDim m As T\n\
         Sub S()\nDim n As Long, i As Integer, y As Double, s As String\n{body}\n\
         End Sub\nSub H(x As Long)\nEnd Sub\n"
    );
    let lowered = lower(&source);
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(expected), "{body}");
}

/// A field is reached as a module's variable is, at the record's place plus the
/// field's place within the record.
#[test]
fn fields_are_read_from_the_modules_data() {
    check("i = m.a", "93 08 00 04 00 70 76 ff 14");
    check("n = m.b", "94 08 00 08 00 71 78 ff 14");
    check("y = m.c", "97 08 00 0c 00 74 6c ff 14");
    check("s = m.d", "94 08 00 14 00 43 68 ff 14");
    check("i = m.e", "fd d0 08 00 18 00 fc 14 70 76 ff 14");
    check("i = m.f", "fd d0 08 00 19 00 fc 14 70 76 ff 14");
    check("y = m.v", "07 08 00 1c 00 42 74 6c ff 14");
}

#[test]
fn fields_are_stored_into_the_modules_data() {
    check("m.a = i", "6b 76 ff 98 08 00 04 00 14");
    check("m.b = n", "6c 78 ff 99 08 00 08 00 14");
    check("m.c = y", "6f 6c ff 9c 08 00 0c 00 14");
    check("m.d = s", "6c 68 ff 54 08 00 14 00 14");
    check("m.f = 2", "f4 02 fc 0d fd e0 08 00 19 00 14");
    check("m.v = n", "6c 78 ff fd 69 58 ff fd e6 08 00 1c 00 14");
}

#[test]
fn a_field_is_passed_by_its_address_in_the_modules_data() {
    check("H m.b", "07 08 00 08 00 0a 00 00 04 00 14");
}

/// `Public` variables are placed first, so this record starts the data.
#[test]
fn a_public_record_is_placed_ahead_of_private_variables() {
    let lowered = lower(
        "Type T\na As Long\nb As Long\nEnd Type\nDim pad As Long\nPublic m As T\n\
         Sub S()\nm.b = m.a\nEnd Sub\n",
    );
    assert_eq!(
        lowered.module().procs[0].code.to_vec(),
        bytes("94 08 00 00 00 99 08 00 04 00 14")
    );
}

#[test]
fn a_field_that_is_an_array_or_a_record_is_refused() {
    for body in ["n = m.i.x", "n = m.r(1)"] {
        let source = format!(
            "Type I\nx As Long\nEnd Type\nType T\ni As I\nr(3) As Long\nEnd Type\n\
             Dim m As T\nSub S()\nDim n As Long\n{body}\nEnd Sub\n"
        );
        assert!(lower(&source).result.is_err(), "{body}");
    }
    let source = "Type T\nt As String * 4\nEnd Type\nDim m As T\n\
                  Sub S()\nDim s As String\ns = m.t\nEnd Sub\n";
    assert_eq!(lower(source).result.err(), Some(LowerErrorKind::UnsupportedType));
}
