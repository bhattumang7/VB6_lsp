//! Array elements read in expressions.

mod common;

use common::{bytes, lower};
use vb6_codegen::LowerErrorKind;

#[track_caller]
fn check(source: &str, expected: &str) {
    let lowered = lower(source);
    assert_eq!(lowered.module().procs[0].code.to_vec(), bytes(expected), "{source}");
}

/// `r = a(i)` for a local dynamic array and a result of the element's type:
/// the index, the array's address, the element load and the store.
#[test]
fn an_element_of_a_one_dimensional_local_array_by_type() {
    for (ty, expected) in [
        ("Byte", "6c 70 ff 6c 78 ff fc 90 fc f0 76 ff 14"),
        ("Integer", "6c 70 ff 6c 78 ff 9d 70 76 ff 14"),
        ("Boolean", "6c 70 ff 6c 78 ff 9d 70 76 ff 14"),
        ("Long", "6c 70 ff 6c 78 ff 9e 71 74 ff 14"),
        ("Single", "6c 70 ff 6c 78 ff a0 73 74 ff 14"),
        ("Double", "6c 6c ff 6c 78 ff a1 74 70 ff 14"),
        ("Date", "6c 6c ff 6c 78 ff a1 74 70 ff 14"),
        ("Currency", "6c 6c ff 6c 78 ff 9f 72 70 ff 14"),
        ("String", "6c 70 ff 6c 78 ff 9e 43 74 ff 14"),
    ] {
        check(&format!("Sub S()\nDim a() As {ty}, r As {ty}, i As Long\nr = a(i)\nEnd Sub\n"), expected);
    }
}

/// With two or more indices the element's address is computed from their
/// number, and the value loaded through it.
#[test]
fn an_element_of_a_two_dimensional_local_array_by_type() {
    for (ty, expected) in [
        ("Byte", "6c 50 ff f5 02 00 00 00 04 5c ff a7 02 00 fd 70 00 00 fc f0 56 ff 14"),
        ("Integer", "6c 50 ff f5 02 00 00 00 04 5c ff a7 02 00 89 00 00 70 56 ff 14"),
        ("Long", "6c 50 ff f5 02 00 00 00 04 5c ff a7 02 00 8a 00 00 71 54 ff 14"),
        ("Single", "6c 50 ff f5 02 00 00 00 04 5c ff a7 02 00 8c 00 00 73 54 ff 14"),
        ("Double", "6c 4c ff f5 02 00 00 00 04 5c ff a7 02 00 8d 00 00 74 50 ff 14"),
        ("Currency", "6c 4c ff f5 02 00 00 00 04 5c ff a7 02 00 8b 00 00 72 50 ff 14"),
        ("Boolean", "6c 50 ff f5 02 00 00 00 04 5c ff a7 02 00 89 00 00 70 56 ff 14"),
        ("Date", "6c 4c ff f5 02 00 00 00 04 5c ff a7 02 00 8d 00 00 74 50 ff 14"),
        ("String", "6c 50 ff f5 02 00 00 00 04 5c ff a7 02 00 8a 00 00 43 54 ff 14"),
    ] {
        check(
            &format!("Sub S()\nDim a(3, 4) As {ty}, r As {ty}, i As Long\nr = a(i, 2)\nEnd Sub\n"),
            expected,
        );
    }
    check(
        "Sub S()\nDim a() As Long, r As Long\nr = a(1, 2, 3)\nEnd Sub\n",
        "f5 01 00 00 00 f5 02 00 00 00 f5 03 00 00 00 6c 78 ff a7 03 00 8a 00 00 71 74 ff 14",
    );
}

#[test]
fn an_element_of_an_array_of_the_module() {
    for (ty, store) in [
        ("Byte", "fc 90 fc f0 7a ff"),
        ("Integer", "9d 70 7a ff"),
        ("Long", "9e 71 78 ff"),
        ("Single", "a0 73 78 ff"),
        ("Double", "a1 74 74 ff"),
        ("Currency", "9f 72 74 ff"),
        ("String", "9e 43 78 ff"),
    ] {
        check(
            &format!("Dim a() As {ty}\nSub S()\nDim r As {ty}\nr = a(1)\nEnd Sub\n"),
            &format!("f5 01 00 00 00 94 08 00 00 00 {store} 14"),
        );
    }
    check(
        "Dim q(3, 3) As Double\nSub S()\nDim r As Double\nr = q(1, 2)\nEnd Sub\n",
        "f5 01 00 00 00 f5 02 00 00 00 07 08 00 04 00 a7 02 00 8d 00 00 74 74 ff 14",
    );
}

/// An array parameter's slot already holds the array's address.
#[test]
fn an_element_of_an_array_parameter() {
    check(
        "Sub S(a() As Long)\nDim r As Long\nr = a(2)\nEnd Sub\n",
        "f5 02 00 00 00 80 0c 00 9e 71 78 ff 14",
    );
    check(
        "Sub S(a() As Long)\nDim r As Long\nr = a(2, 3)\nEnd Sub\n",
        "f5 02 00 00 00 f5 03 00 00 00 80 0c 00 a7 02 00 8a 00 00 71 78 ff 14",
    );
}

/// The element has the array's element type, so it is converted as a variable
/// of that type is.
#[test]
fn an_element_within_larger_expressions() {
    let declarations = "Dim a() As Long, d() As Double, s() As String, f() As Single\n\
                        Dim y As Double, t As String\n";
    for (statement, expected) in [
        ("y = a(1)", "f5 01 00 00 00 6c 78 ff 9e ec 74 64 ff 14"),
        ("y = a(a(1))", "f5 01 00 00 00 6c 78 ff 9e 6c 78 ff 9e ec 74 64 ff 14"),
        ("y = -a(1)", "f5 01 00 00 00 6c 78 ff 9e b8 ec 74 64 ff 14"),
        ("y = Abs(d(1))", "f5 01 00 00 00 6c 74 ff a1 bd 74 64 ff 14"),
        ("y = CSng(d(1))", "f5 01 00 00 00 6c 74 ff a1 fc 40 74 64 ff 14"),
        ("y = CSng(f(1))", "f5 01 00 00 00 6c 6c ff a0 74 64 ff 14"),
        (
            "t = s(1) & s(2)",
            "f5 01 00 00 00 6c 70 ff 9e f5 02 00 00 00 6c 70 ff 9e 2a 31 60 ff 14",
        ),
        ("y = Len(s(1))", "f5 01 00 00 00 6c 70 ff 9e 4a ec 74 64 ff 14"),
        ("a(1) = a(2)", "f5 02 00 00 00 6c 78 ff 9e f5 01 00 00 00 6c 78 ff a3 14"),
        ("d(1) = d(2)", "f5 02 00 00 00 6c 74 ff a1 f5 01 00 00 00 6c 74 ff a6 14"),
        ("d(1) = a(2)", "f5 02 00 00 00 6c 78 ff 9e ec f5 01 00 00 00 6c 74 ff a6 14"),
    ] {
        check(&format!("Sub S()\n{declarations}{statement}\nEnd Sub\n"), expected);
    }
}

/// An element is an operand of a `Variant` operator: a `Variant` one by its
/// address, any other through a temporary that does not own what it holds.
#[test]
fn an_element_as_a_variant_operand() {
    let declarations = "Dim a() As Long, s() As String, v() As Variant, q(2, 2) As Variant\n\
                        Dim x, w\n";
    for (statement, expected) in [
        ("x = a(1)", "f5 01 00 00 00 6c 78 ff 9e fd 69 1c ff fc f6 3c ff 14"),
        ("x = w + a(1)", "04 2c ff f5 01 00 00 00 6c 78 ff 9e fd 69 1c ff fb 94 0c ff fc f6 3c ff 14"),
        ("x = w & s(1)", "04 2c ff f5 01 00 00 00 6c 74 ff 9e 46 1c ff fb ef 0c ff fc f6 3c ff 14"),
        ("x = w + v(1)", "04 2c ff f5 01 00 00 00 6c 70 ff 40 fb 94 1c ff fc f6 3c ff 14"),
        ("x = v(1) + v(2)", "f5 01 00 00 00 6c 70 ff 40 f5 02 00 00 00 6c 70 ff 40 fb 94 1c ff fc f6 3c ff 14"),
        ("x = w + q(1, 2)", "04 2c ff f5 01 00 00 00 f5 02 00 00 00 04 50 ff a8 02 00 fb 94 1c ff fc f6 3c ff 14"),
        ("x = w & (s(1) & s(2))", "04 2c ff f5 01 00 00 00 6c 74 ff 9e f5 02 00 00 00 6c 74 ff 9e 2a 46 1c ff fb ef 0c ff fc f6 3c ff 35 1c ff 14"),
    ] {
        check(&format!("Sub S()\n{declarations}{statement}\nEnd Sub\n"), expected);
    }
}

#[test]
fn elements_that_are_not_read() {
    for (source, error) in [
        ("Sub S()\nDim a(3) As String * 4, t As String\nt = a(1)\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Dim a(3) As String * 4\nSub S()\nDim t As String\nt = a(1)\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Sub S()\nDim a(3) As Object, t As Long\nt = a(1)\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        // A `Variant` element that is neither a `Variant` operand nor assigned.
        ("Sub S()\nDim v(3) As Variant, a(3) As Long, y As Long\ny = a(v(1))\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Sub S()\nStatic a(3) As Long\nDim y As Long\ny = a(1)\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Type T\nn As Long\nEnd Type\nSub S()\nDim a(3) As T, y As Long\ny = a(1)\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Sub S()\nDim a(3) As Long, y As Long\ny = a(1, 2)\nEnd Sub\n", LowerErrorKind::UnsupportedNode),
    ] {
        assert_eq!(lower(source).result.err(), Some(error), "{source}");
    }
}

/// An element is stored from the value, the indices and the array's address,
/// by the instruction for the element's type: with one index through the
/// array, with more through the element's address.
#[test]
fn an_element_store_by_type_and_number_of_dimensions() {
    for (ty, load, store, two_load, two_store) in [
        ("Byte", "fc 90", "fc a0", "fd 70", "fd 80"),
        ("Integer", "9d", "a2", "89", "8e"),
        ("Boolean", "9d", "a2", "89", "8e"),
        ("Long", "9e", "a3", "8a", "8f"),
        ("Single", "a0", "a5", "8c", "91"),
        ("Double", "a1", "a6", "8d", "92"),
        ("Date", "a1", "a6", "8d", "92"),
        ("Currency", "9f", "a4", "8b", "90"),
    ] {
        check(
            &format!("Sub S()\nDim a() As {ty}\na(1) = a(2)\nEnd Sub\n"),
            &format!(
                "f5 02 00 00 00 6c 78 ff {load} f5 01 00 00 00 6c 78 ff {store} 14"
            ),
        );
        check(
            &format!("Sub S()\nDim a() As {ty}\na(1, 2) = a(3, 4)\nEnd Sub\n"),
            &format!(
                "f5 03 00 00 00 f5 04 00 00 00 6c 78 ff a7 02 00 {two_load} 00 00 \
                 f5 01 00 00 00 f5 02 00 00 00 6c 78 ff a7 02 00 {two_store} 00 00 14"
            ),
        );
    }
}

/// A fixed-size array of the module is stored into as a local one is, its
/// address being that of the module's data.
#[test]
fn an_element_store_into_a_fixed_array_of_the_module() {
    for (statement, expected) in [
        ("a(0) = 1", "f5 01 00 00 00 f5 00 00 00 00 07 08 00 04 00 a3 14"),
        ("a(n) = 1", "f5 01 00 00 00 6c 78 ff 07 08 00 04 00 a3 14"),
        ("a(cOk) = 1", "f5 01 00 00 00 f5 02 00 00 00 07 08 00 04 00 a3 14"),
        ("a(1) = a(2)", "f5 02 00 00 00 07 08 00 04 00 9e f5 01 00 00 00 07 08 00 04 00 a3 14"),
    ] {
        check(
            &format!("Dim a(3) As Long\nConst cOk = 2\nSub S()\nDim n As Long\n{statement}\nEnd Sub\n"),
            expected,
        );
    }
}

#[test]
fn an_element_store_into_an_array_of_the_module_by_type_and_number_of_dimensions() {
    for (ty, load, store, two_load, two_store) in [
        ("Byte", "fc 90", "fc a0", "fd 70", "fd 80"),
        ("Integer", "9d", "a2", "89", "8e"),
        ("Boolean", "9d", "a2", "89", "8e"),
        ("Long", "9e", "a3", "8a", "8f"),
        ("Single", "a0", "a5", "8c", "91"),
        ("Double", "a1", "a6", "8d", "92"),
        ("Date", "a1", "a6", "8d", "92"),
        ("Currency", "9f", "a4", "8b", "90"),
    ] {
        check(
            &format!("Dim a(3) As {ty}\nSub S()\na(1) = a(2)\nEnd Sub\n"),
            &format!(
                "f5 02 00 00 00 07 08 00 04 00 {load} f5 01 00 00 00 07 08 00 04 00 {store} 14"
            ),
        );
        check(
            &format!("Dim a(3, 4) As {ty}\nSub S()\na(1, 2) = a(3, 4)\nEnd Sub\n"),
            &format!(
                "f5 03 00 00 00 f5 04 00 00 00 07 08 00 04 00 a7 02 00 {two_load} 00 00 \
                 f5 01 00 00 00 f5 02 00 00 00 07 08 00 04 00 a7 02 00 {two_store} 00 00 14"
            ),
        );
    }
}

/// A `String` element is copied into the array and a `Variant` one moved or
/// copied into it, as into a local array.
#[test]
fn a_string_or_variant_element_store_into_an_array_of_the_module() {
    for (declaration, statement, expected) in [
        ("a(3) As String", "a(1) = \"x\"", "1b 00 00 f5 01 00 00 00 07 08 00 04 00 3b 14"),
        (
            "a(3) As String",
            "a(1) = s & s",
            "6c 78 ff 6c 78 ff 2a 23 64 ff f5 01 00 00 00 07 08 00 04 00 3b 2f 64 ff 14",
        ),
        (
            "a(3, 3) As String",
            "a(1, 2) = s",
            "6c 78 ff f5 01 00 00 00 f5 02 00 00 00 07 08 00 04 00 a7 02 00 fd 91 00 00 14",
        ),
        ("a(3) As Variant", "a(1) = 5", "28 58 ff 05 00 f5 01 00 00 00 07 08 00 04 00 52 14"),
        (
            "a(3) As Variant",
            "a(1) = s & s",
            "6c 78 ff 6c 78 ff 2a 46 58 ff f5 01 00 00 00 07 08 00 04 00 52 35 58 ff 14",
        ),
        (
            "a(3, 3) As Variant",
            "a(1, 2) = v",
            "04 68 ff f5 01 00 00 00 f5 02 00 00 00 07 08 00 04 00 a7 02 00 fd 90 00 00 14",
        ),
    ] {
        check(
            &format!("Dim {declaration}\nSub S()\nDim s As String, v\n{statement}\nEnd Sub\n"),
            expected,
        );
    }
}

/// A dynamic array's variable holds a reference to the array, so a store loads
/// it: from the module's data, or through the address an array parameter is.
#[test]
fn an_element_store_into_a_dynamic_array_of_the_module_or_a_parameter() {
    for (declaration, header, array) in
        [("Dim a() As Long", "Sub S()", "94 08 00 00 00"), ("", "Sub S(a() As Long)", "80 0c 00")]
    {
        check(
            &format!("{declaration}\n{header}\na(1) = 2\nEnd Sub\n"),
            &format!("f5 02 00 00 00 f5 01 00 00 00 {array} a3 14"),
        );
        check(
            &format!("{declaration}\n{header}\na(1, 2) = 3\nEnd Sub\n"),
            &format!("f5 03 00 00 00 f5 01 00 00 00 f5 02 00 00 00 {array} a7 02 00 8f 00 00 14"),
        );
    }
}

#[test]
fn element_stores_into_arrays_of_the_module_that_are_not_made() {
    for (source, error) in [
        ("Dim a(3) As String * 4\nSub S()\na(1) = \"x\"\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Dim a(3) As Object\nSub S()\na(1) = 2\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Type T\nn As Long\nEnd Type\nDim a(3) As T\nSub S()\na(1) = 2\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Dim a(3, 4) As Long\nSub S()\na(1) = 2\nEnd Sub\n", LowerErrorKind::UnsupportedNode),
    ] {
        assert_eq!(lower(source).result.err(), Some(error), "{source}");
    }
}

#[test]
fn element_stores_that_are_not_made() {
    for (source, error) in [
        ("Sub S()\nDim a(3) As String * 4\na(1) = \"x\"\nEnd Sub\n", LowerErrorKind::UnsupportedType),
        ("Sub S()\nDim a(3, 4) As Long\na(1) = 2\nEnd Sub\n", LowerErrorKind::UnsupportedNode),
    ] {
        assert_eq!(lower(source).result.err(), Some(error), "{source}");
    }
}
