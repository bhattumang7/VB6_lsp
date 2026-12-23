//! Declarations made from the constants of other modules and of the libraries.

mod common;

use common::*;
use vb6_compile::*;

fn compile_modules(
    texts: &[&str],
    references: &[ReferencedLibrary],
) -> Result<Vec<u8>, CompileError> {
    let names = ["Module1", "Module2", "Module3"];
    let sources: Vec<Source> =
        texts.iter().zip(names).map(|(text, name)| parse(name, text)).collect();
    let mut project = project(sources.iter().map(Source::module).collect());
    project.references = references.to_vec();
    compile(project)
}

fn object_of(texts: &[&str]) -> Vec<u8> {
    compile_modules(texts, &[]).unwrap()
}

/// A module that stores the value of the constant it declares with `value`.
fn declaring(ty: &str, value: &str) -> String {
    format!("Const M = {value}\nDim n As {ty}\n\nSub Main()\n    n = M\nEnd Sub\n")
}

#[test]
fn a_constant_made_from_a_library_constant_has_its_value() {
    for (named, written) in [
        ("vbRed", "&HFF&"),
        ("ColorConstants.vbRed", "&HFF&"),
        ("VBRUN.vbRed", "&HFF&"),
        ("VBRUN.ColorConstants.vbRed", "&HFF&"),
        ("vbBlue + 1", "&HFF0001"),
        ("vbObjectError", "&H80040000"),
        ("VBA.Constants.vbObjectError", "&H80040000"),
        ("Constants.vbObjectError", "&H80040000"),
        ("VBA.vbInformation", "64&"),
        ("VbMsgBoxStyle.vbInformation", "64&"),
    ] {
        let named_object = object_of(&[&declaring("Long", named)]);
        assert_eq!(named_object, object_of(&[&declaring("Long", written)]), "{named}");
    }
}

#[test]
fn a_string_constant_made_from_a_library_constant_has_its_characters() {
    let written = object_of(&[&declaring("String", "\"XY\"")]);
    let characters = |pair: [u8; 4]| {
        let at = written.windows(4).position(|w| w == b"X\0Y\0").expect("the literal");
        let mut object = written.clone();
        object[at..at + 4].copy_from_slice(&pair);
        object
    };
    for named in ["vbCrLf", "VBA.vbCrLf", "vbNewLine", "Constants.vbCrLf"] {
        let object = object_of(&[&declaring("String", named)]);
        assert_eq!(object, characters([b'\r', 0, b'\n', 0]), "{named}");
    }
}

#[test]
fn an_optional_default_takes_a_library_constant() {
    let optional = |default: &str| {
        format!(
            "Dim n As Long\nSub S(Optional ByVal p As Long = {default})\n    n = p\nEnd Sub\n\
             Sub Main()\n    S\nEnd Sub\n"
        )
    };
    assert_eq!(object_of(&[&optional("vbRed")]), object_of(&[&optional("&HFF&")]));
}

#[test]
fn a_referenced_library_gives_its_constants_only_when_nothing_can_come_first() {
    use ReferencedLibrary::{OleAutomation, Unknown};
    let written = object_of(&[&declaring("Long", "2&")]);
    for named in ["Gray", "OLE_TRISTATE.Gray"] {
        let text = declaring("Long", named);
        for references in [&[OleAutomation][..], &[OleAutomation, Unknown]] {
            assert_eq!(compile_modules(&[&text], references).unwrap(), written, "{named}");
        }
        for references in [&[][..], &[Unknown], &[Unknown, OleAutomation]] {
            assert_refused(compile_modules(&[&text], references), "UnsupportedType", named);
        }
    }
    let qualified = declaring("Long", "stdole.Gray");
    let object = compile_modules(&[&qualified], &[Unknown, OleAutomation]).unwrap();
    assert_eq!(object, written);
}

fn assert_refused(result: Result<Vec<u8>, CompileError>, kind: &str, what: &str) {
    match result {
        Err(CompileError::Lower { module, error }) => {
            assert_eq!((module.as_str(), format!("{:?}", error.kind)), ("Module1", kind.into()), "{what}");
        }
        other => panic!("{what}: {:?}", other.map(|object| object.len())),
    }
}

#[test]
fn a_constant_made_from_no_string_has_no_value() {
    for value in ["vbNullString", "VBA.vbNullString"] {
        let text = declaring("String", value);
        assert_refused(compile_modules(&[&text], &[]), "UnsupportedType", value);
    }
}

#[test]
fn an_enumeration_of_a_library_has_only_its_constants() {
    for member in ["ColorConstants.vbPink", "VbMsgBoxStyle.vbRed"] {
        let text = format!("Sub Main()\n    Dim n As Long\n    n = {member}\nEnd Sub\n");
        match compile_modules(&[&text], &[]) {
            Err(CompileError::Binding { module, diagnostics }) => {
                let codes: Vec<u32> = diagnostics.iter().map(|d| d.code).collect();
                assert_eq!((module.as_str(), codes), ("Module1", vec![461]), "{member}");
            }
            other => panic!("{member}: {:?}", other.map(|object| object.len())),
        }
    }
}

/// A library constant used by a statement is not compiled yet, wherever it stands.
#[test]
fn a_library_constant_in_a_procedure_is_refused() {
    let statements = [
        "n = vbRed",
        "n = VBA.vbInformation",
        "n = ColorConstants.vbRed",
        "n = -vbRed",
        "n = (vbRed)",
        "n = n + vbRed",
        "s = vbCrLf",
        "s = VBA.vbCrLf",
        "s = vbNullString",
        "s = s & vbCrLf",
        "S1 vbRed",
        "S1 (vbRed)",
        "S2 vbCrLf",
        "Api vbNullString",
        "Api VBA.vbNullString",
        "If n = vbRed Then n = 1",
        "If s = vbNullString Then n = 1",
        "For n = 0 To vbRed\nNext",
        "Select Case n\nCase vbRed\nEnd Select",
        "a(vbOKOnly) = 1",
        "n = Len(vbCrLf)",
    ];
    for statement in statements {
        let text = format!(
            "Declare Sub Api Lib \"k\" (ByVal p As String)\n\
             Dim n As Long\nDim s As String\nDim a(3) As Long\n\n\
             Sub S1(p As Long)\nEnd Sub\nSub S2(ByVal p As String)\nEnd Sub\n\
             Sub Main()\n    {statement}\nEnd Sub\n"
        );
        match compile_modules(&[&text], &[]) {
            Err(CompileError::Lower { module, .. }) => assert_eq!(module, "Module1", "{statement}"),
            other => panic!("{statement}: {:?}", other.map(|object| object.len())),
        }
    }
}

/// A constant of another module that is made from one of a third module, or of a library, has
/// its value in the declarations of a fourth place.
#[test]
fn constants_made_from_constants_of_other_modules_have_their_values() {
    let used = |value: &str| declaring("Long", value);
    let plain = "Public kept As Long\n";
    let first = "Public Const A As Long = 7\n";
    let second = "Public Const B = A + 1\nPublic Enum E\n    one = B\n    two\nEnd Enum\n";
    for (named, written) in [("B", "8&"), ("Module2.B", "8&"), ("E.two", "9&"), ("one", "8&")] {
        let caller = used(named);
        // The module that uses the constant is listed last, as its declarations name others.
        let made = compile_modules(&[first, second, &caller], &[]).unwrap();
        let literal = used(written);
        assert_eq!(made, compile_modules(&[first, second, &literal], &[]).unwrap(), "{named}");
    }
    let library = "Public Const B = vbBlue\n";
    let caller = used("B + 1");
    let literal = used("&HFF0001");
    assert_eq!(object_of(&[library, plain, &caller]), object_of(&[library, plain, &literal]));
}

/// A project's own constant comes before a library's, and another module's private one does
/// not hide it.
#[test]
fn a_project_name_comes_before_a_library_name() {
    let public = "Public Const vbRed As Long = 5\n";
    let caller = declaring("Long", "vbRed");
    let literal = declaring("Long", "5&");
    assert_eq!(object_of(&[public, &caller]), object_of(&[public, &literal]));
    let private = "Private Const vbRed As Long = 5\n";
    let literal = declaring("Long", "&HFF&");
    assert_eq!(object_of(&[private, &caller]), object_of(&[private, &literal]));
}
