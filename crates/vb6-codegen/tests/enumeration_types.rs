//! Values declared with an enumeration's name.

mod common;

use common::{bytes, lower};
use vb6_codegen::lower::LowerErrorKind;

/// The code of every procedure of `source`, in declaration order.
#[track_caller]
fn codes(source: &str) -> Vec<Vec<u8>> {
    let lowered = lower(source);
    lowered.module().procs.iter().map(|proc| proc.code.to_vec()).collect()
}

/// `body` lowers to the same code with `E` standing for an enumeration as with
/// `Long` written in its place.
#[track_caller]
fn same_as_long(body: &str) -> Vec<Vec<u8>> {
    let with_enum = codes(&format!("Enum E\nx\ny\nEnd Enum\n{body}"));
    assert_eq!(with_enum, codes(&body.replace(" E\n", " Long\n").replace(" E)", " Long)")), "{body}");
    with_enum
}

#[test]
fn a_parameter_by_value_is_a_long() {
    let code = same_as_long("Sub S(ByVal p As E)\nDim n As Long\nn = p\nEnd Sub\n");
    assert_eq!(code, [bytes("6c 0c 00 71 78 ff 14")]);
}

#[test]
fn a_parameter_by_reference_is_a_long() {
    let code = same_as_long(
        "Sub S(p As E)\nDim n As Long\nn = p\np = n\nn = p + 1\nIf p = 1 Then p = 0\nEnd Sub\n",
    );
    assert_eq!(
        code,
        [bytes(
            "80 0c 00 71 78 ff 6c 78 ff 85 0c 00 \
             80 0c 00 f5 01 00 00 00 aa 71 78 ff \
             80 0c 00 f5 01 00 00 00 c7 1c 2c 00 f5 00 00 00 00 85 0c 00 14"
        )]
    );
}

#[test]
fn arguments_of_and_for_parameters_of_an_enumeration() {
    let code = same_as_long(
        "Sub S(n As Long, v As E)\nG n\nG v\nH v\nH 2\nEnd Sub\n\
         Sub G(p As E)\nEnd Sub\nSub H(ByVal p As E)\nEnd Sub\n",
    );
    assert_eq!(
        code,
        [
            bytes(
                "6c 0c 00 0a 00 00 04 00 6c 10 00 0a 00 00 04 00 \
                 80 10 00 0a 01 00 04 00 f5 02 00 00 00 0a 01 00 04 00 14"
            ),
            bytes("14"),
            bytes("14"),
        ]
    );
}

#[test]
fn locals_module_variables_arrays_and_record_members() {
    same_as_long("Sub S()\nDim v As E\nv = 1\nG v\nEnd Sub\nSub G(p As E)\nEnd Sub\n");
    same_as_long("Dim m As E\nSub S()\nm = 1\nDim n As Long\nn = m\nG m\nEnd Sub\nSub G(p As E)\nEnd Sub\n");
    same_as_long("Sub S()\nDim a(3) As E\nDim b() As E\na(1) = 2\nEnd Sub\n");
    same_as_long("Sub S(a() As E)\nDim n As Long\nn = a(1)\nEnd Sub\n");
    same_as_long("Type T\nf As E\nEnd Type\nSub S(t1 As T)\nt1.f = 2\nDim u As T\nu.f = 1\nEnd Sub\n");
    same_as_long("Sub S()\nStatic v As E\nv = 1\nEnd Sub\n");
}

#[test]
fn results_and_conversions() {
    same_as_long(
        "Function F(p As E) As E\nF = p\nEnd Function\n\
         Sub S()\nDim v As E\nv = F(v)\nDim w As Variant\nw = v\nDim s As String\ns = v\n\
         Select Case v\nCase 1\nEnd Select\nFor v = 0 To 1\nNext\nDebug.Print v\nEnd Sub\n",
    );
}

#[test]
fn a_member_of_an_enumeration_is_not_lowered() {
    let source = "Enum E\nx\nEnd Enum\nSub S(p As E)\np = x\nEnd Sub\n";
    assert_eq!(lower(source).result.err(), Some(LowerErrorKind::Unresolved));
}
