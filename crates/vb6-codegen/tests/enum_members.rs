//! References to the members of an enumeration.

mod common;

use common::{bytes, lower};
use vb6_codegen::lower::LowerErrorKind;

const ENUM: &str = "Enum E\nred\ngreen = 5\nblue\nbig = 70000\nlow = -2\nEnd Enum\n";
const CONSTS: &str = "Const red As Long = 0\nConst green As Long = 5\nConst blue As Long = 6\n\
                      Const big As Long = 70000\nConst low As Long = -2\n";

/// `body` lowers to the same code with the members of an enumeration as with
/// `Long` constants of their values.
#[track_caller]
fn same_as_constants(body: &str) -> Vec<Vec<u8>> {
    let codes = |declarations: &str| -> Vec<Vec<u8>> {
        let lowered = lower(&format!("{declarations}{body}"));
        lowered.module().procs.iter().map(|proc| proc.code.to_vec()).collect()
    };
    let members = codes(ENUM);
    assert_eq!(members, codes(CONSTS), "{body}");
    members
}

#[test]
fn a_member_is_a_long_constant_of_its_value() {
    let code = same_as_constants(
        "Sub S()\nDim n As Long\nn = red\nn = green\nn = blue\nn = big\nn = low\nEnd Sub\n",
    );
    assert_eq!(
        code,
        [bytes(
            "f5 00 00 00 00 71 78 ff f5 05 00 00 00 71 78 ff f5 06 00 00 00 71 78 ff \
             f5 70 11 01 00 71 78 ff f5 fe ff ff ff 71 78 ff 14"
        )]
    );
}

#[test]
fn members_in_expressions_and_conditions() {
    same_as_constants(
        "Sub S()\nDim n As Long, b As Boolean\nn = green + 1\nn = -green\nn = Not blue\n\
         n = green * blue\nn = n + green\nb = (n = blue)\nIf n = green Then n = red\n\
         Do While n < big\nLoop\nEnd Sub\n",
    );
}

#[test]
fn members_converted_to_the_type_assigned() {
    same_as_constants(
        "Sub S()\nDim i As Integer, c As Currency, d As Double, s As String, v As Variant\n\
         Dim y As Byte\ni = green\nc = green\nd = blue\ns = green\nv = green\ny = green\nEnd Sub\n",
    );
}

#[test]
fn members_as_case_values_and_loop_bounds() {
    same_as_constants(
        "Sub S()\nDim n As Long\nSelect Case n\nCase red\nCase green To blue\n\
         Case Is > big\nEnd Select\nFor n = red To blue Step green\nNext\nEnd Sub\n",
    );
}

#[test]
fn members_as_arguments_and_indices() {
    same_as_constants(
        "Sub S()\nDim a(9) As Long\na(green) = blue\na(1) = a(green)\nG green\nG (blue)\nH green\n\
         End Sub\nSub G(p As Long)\nEnd Sub\nSub H(ByVal p As Long)\nEnd Sub\n",
    );
}

#[test]
fn a_local_of_the_same_name_hides_the_member() {
    same_as_constants("Sub S()\nDim red As Long, n As Long\nred = 2\nn = red\nEnd Sub\n");
}

#[test]
fn a_member_cannot_be_assigned() {
    assert!(lower(&format!("{ENUM}Sub S()\nred = 1\nEnd Sub\n")).result.is_err());
}

#[test]
fn a_name_two_enumerations_declare_is_ambiguous() {
    let source = "Enum A\nx\ny\nEnd Enum\nEnum B\nX\nEnd Enum\n";
    let ambiguous = lower(&format!("{source}Sub S()\nDim n As Long\nn = x\nEnd Sub\n"));
    assert_eq!(ambiguous.result.err(), Some(LowerErrorKind::AmbiguousName));
    // The name neither enumeration shares is unaffected.
    let other = lower(&format!("{source}Sub S()\nDim n As Long\nn = y\nEnd Sub\n"));
    assert_eq!(other.module().procs[0].code.to_vec(), bytes("f5 01 00 00 00 71 78 ff 14"));
}
