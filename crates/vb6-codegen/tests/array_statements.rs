//! `Erase` and `ReDim` on the kinds of array storage.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

#[track_caller]
fn check(source: &str, procedure: usize, expected: &str) {
    let lowered = lower(source);
    assert_eq!(
        lowered.module().procs[procedure].code.to_vec(),
        bytes(expected),
        "{source}"
    );
}

#[track_caller]
fn refused(source: &str, kind: LowerErrorKind) {
    assert_eq!(lower(source).result.expect_err(source), kind, "{source}");
}

#[test]
fn erasing_a_local_dynamic_array_frees_it() {
    for ty in [
        "Byte", "Boolean", "Integer", "Long", "Single", "Double", "Currency", "Date", "String",
        "Variant",
    ] {
        check(
            &format!("Sub S()\nDim a() As {ty}\nErase a\nEnd Sub\n"),
            0,
            "04 78 ff 5a 14",
        );
    }
}

/// The temporary lies below every local, including those declared after the
/// array.
#[test]
fn erasing_an_array_of_declared_size_goes_through_a_temporary() {
    check(
        "Sub S()\nDim a(10) As Long\nErase a\nEnd Sub\n",
        0,
        "04 64 ff 59 5c ff 5a 14",
    );
    check(
        "Sub S()\nDim a(10) As Long, x As Long\nErase a\nEnd Sub\n",
        0,
        "04 64 ff 59 58 ff 5a 14",
    );
}

#[test]
fn erasing_several_arrays_takes_each_in_turn() {
    check(
        "Sub S()\nDim a() As Long, b() As Long\nErase a, b\nEnd Sub\n",
        0,
        "04 78 ff 5a 04 74 ff 5a 14",
    );
    refused(
        "Sub S()\nDim a(3) As Long, b(3) As Long\nErase a, b\nEnd Sub\n",
        LowerErrorKind::UnsupportedNode,
    );
}

#[test]
fn erasing_an_array_of_the_module() {
    check(
        "Dim a() As Long\nSub S()\nErase a\nEnd Sub\n",
        0,
        "07 08 00 00 00 5a 14",
    );
    check(
        "Dim a(3) As Long\nSub S()\nErase a\nEnd Sub\n",
        0,
        "07 08 00 04 00 59 78 ff 5a 14",
    );
}

/// The parameter already holds the address of the caller's array variable.
#[test]
fn erasing_an_array_parameter() {
    check(
        "Sub S(a() As Long)\nErase a\nEnd Sub\n",
        0,
        "6c 0c 00 5a 14",
    );
}

#[test]
fn erasing_an_array_needing_its_type_described_is_refused() {
    for source in [
        "Private Type R\nx As Long\nEnd Type\nSub S()\nDim a() As R\nErase a\nEnd Sub\n",
        "Sub S()\nDim a() As Object\nErase a\nEnd Sub\n",
        "Dim a() As String * 4\nSub S()\nErase a\nEnd Sub\n",
    ] {
        refused(source, LowerErrorKind::UnsupportedType);
    }
    refused(
        "Sub S()\nDim v As Variant\nErase v\nEnd Sub\n",
        LowerErrorKind::UnsupportedNode,
    );
}

#[test]
fn an_array_of_declared_size_cannot_be_redimensioned() {
    for statement in ["ReDim a(5)", "ReDim Preserve a(5)"] {
        refused(
            &format!("Sub S()\nDim a(3) As Long\n{statement}\nEnd Sub\n"),
            LowerErrorKind::UnsupportedNode,
        );
    }
}

#[test]
fn every_dimension_of_a_redim_takes_both_bounds() {
    check(
        "Sub S()\nDim a() As Long\nReDim Preserve a(10)\nEnd Sub\n",
        0,
        "f5 00 00 00 00 f5 0a 00 00 00 04 78 ff fe 8f 01 00 03 00 04 00 80 00 14",
    );
    check(
        "Sub S()\nDim a() As Long\nReDim Preserve a(2, 3)\nEnd Sub\n",
        0,
        "f5 00 00 00 00 f5 02 00 00 00 f5 00 00 00 00 f5 03 00 00 00 04 78 ff \
         fe 8f 02 00 03 00 04 00 80 00 14",
    );
}

#[test]
fn redimensioning_an_array_of_the_module() {
    for (statement, opcode) in [("ReDim a(5)", "8e"), ("ReDim Preserve a(5)", "8f")] {
        check(
            &format!("Dim a() As Long\nSub S()\n{statement}\nEnd Sub\n"),
            0,
            &format!(
                "f5 00 00 00 00 f5 05 00 00 00 07 08 00 00 00 fe {opcode} \
                 01 00 03 00 04 00 80 00 14"
            ),
        );
    }
}

#[test]
fn redimensioning_an_array_parameter() {
    check(
        "Sub S(a() As Integer)\nReDim a(1 To 5)\nEnd Sub\n",
        0,
        "f5 01 00 00 00 f5 05 00 00 00 6c 0c 00 fe 8e 01 00 02 00 02 00 80 00 14",
    );
}

#[test]
fn a_bare_bound_under_option_base_one_is_refused() {
    refused(
        "Option Base 1\nSub S()\nDim a() As Long\nReDim a(5)\nEnd Sub\n",
        LowerErrorKind::UnsupportedNode,
    );
    check(
        "Option Base 1\nSub S()\nDim a() As Long\nReDim a(2 To 5)\nEnd Sub\n",
        0,
        "f5 02 00 00 00 f5 05 00 00 00 04 78 ff fe 8e 01 00 03 00 04 00 80 00 14",
    );
}

#[test]
fn a_redim_of_an_unimplemented_element_type_is_refused() {
    refused(
        "Dim a() As String\nSub S()\nReDim a(5)\nEnd Sub\n",
        LowerErrorKind::UnsupportedNode,
    );
    refused(
        "Sub S(a() As Byte)\nReDim a(5)\nEnd Sub\n",
        LowerErrorKind::UnsupportedNode,
    );
}
