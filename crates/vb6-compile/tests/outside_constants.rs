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

/// A module with `statement` in its startup procedure, after its own declarations `own`.
fn using(own: &str, statement: &str) -> String {
    format!(
        "Declare Sub Api Lib \"k\" (ByVal p As String)\n{own}\
         Dim n As Long\nDim s As String\nDim a(3) As Long\n\n\
         Sub S1(p As Long)\nEnd Sub\nSub S2(ByVal p As String)\nEnd Sub\n\
         Sub Main()\n    {statement}\nEnd Sub\n"
    )
}

/// Constants of the module's own with the types and values of the library's.
const OWN: &str = "Const cRed As Long = &HFF&\nConst cInfo As Long = 64\nConst cOk As Long = 0\n\
                   Const cCrLf As String = vbCrLf\n";

/// Each constant gives the code and constant table that a constant of the module's own gives.
#[test]
fn a_library_constant_in_a_procedure_compiles_as_a_constant_of_the_modules_own() {
    for (named, own) in [
        ("n = vbRed", "n = cRed"),
        ("n = vbInformation", "n = cInfo"),
        ("n = -vbRed", "n = -cRed"),
        ("n = (vbRed)", "n = (cRed)"),
        ("n = n + vbRed", "n = n + cRed"),
        ("s = vbCrLf", "s = cCrLf"),
        ("s = s & vbCrLf", "s = s & cCrLf"),
        ("S1 vbRed", "S1 cRed"),
        ("S1 (vbRed)", "S1 (cRed)"),
        ("S1 vbCrLf", "S1 cCrLf"),
        ("S2 vbCrLf", "S2 cCrLf"),
        ("Api vbCrLf", "Api cCrLf"),
        ("If n = vbRed Then n = 1", "If n = cRed Then n = 1"),
        ("For n = 0 To vbRed\nNext", "For n = 0 To cRed\nNext"),
        ("Select Case n\nCase vbRed\nEnd Select", "Select Case n\nCase cRed\nEnd Select"),
        ("n = a(vbOKOnly)", "n = a(cOk)"),
        ("n = Len(vbCrLf)", "n = Len(cCrLf)"),
    ] {
        assert_eq!(object_of(&[&using(OWN, named)]), object_of(&[&using(OWN, own)]), "{named}");
        // The module's own declarations add nothing to the object file.
        assert_eq!(object_of(&[&using("", named)]), object_of(&[&using(OWN, named)]), "{named}");
    }
}

/// The code section of the program that runs `statement`, and its relocations.
fn code_of(statement: &str) -> (Vec<u8>, Vec<(u32, String)>) {
    let object = read(&object_of(&[&using("", statement)]));
    let text = object.section(".text");
    let relocations = relocations(text).into_iter().map(|(at, to)| (at, to.to_owned())).collect();
    (text.data.clone(), relocations)
}

fn occurrences(data: &[u8], part: &[u8]) -> usize {
    data.windows(part.len()).filter(|window| *window == part).count()
}

/// The places of the string literals that are pointed to, with their records.
fn literals(data: &[u8], relocations: &[(u32, String)], characters: &[u8]) -> Vec<u32> {
    relocations
        .iter()
        .filter(|(_, to)| {
            let at = to.strip_prefix(".text+0x").and_then(|at| usize::from_str_radix(at, 16).ok());
            at.and_then(|at| at.checked_sub(4)).is_some_and(|at| data[at..].starts_with(characters))
        })
        .map(|(at, _)| *at)
        .collect()
}

#[test]
fn a_library_constant_is_a_literal_or_an_entry_of_the_constant_table() {
    let (_, empty) = code_of("");
    for (statement, code) in [
        ("n = vbRed", "f5 ff 00 00 00 99 08 00 00 00 14"),
        ("n = vbInformation", "f5 40 00 00 00 99 08 00 00 00 14"),
    ] {
        let (data, relocations) = code_of(statement);
        assert_eq!(occurrences(&data, &hex(code)), 1, "{statement}");
        assert_eq!(relocations.len(), empty.len(), "{statement}");
    }
    // The string is the first entry of the table, holding its length in bytes, its characters
    // and a terminator.
    let (data, relocations) = code_of("s = vbCrLf");
    assert_eq!(occurrences(&data, &hex("1b 00 00 54 08 00 04 00 14")), 1);
    assert_eq!(relocations.len(), empty.len() + 1);
    let record = hex("04 00 00 00 0d 00 0a 00 00 00 00 00");
    assert_eq!(literals(&data, &relocations, &record), [0x58]);
}

/// No string at all is a zero in the code, with nothing in the constant table for it.
#[test]
fn no_string_in_a_procedure_adds_no_constant() {
    let (_, empty) = code_of("");
    // A call has one entry in the table, for the procedure it calls.
    for (statement, code, entries) in [
        ("s = vbNullString", "f5 00 00 00 00 54 08 00 04 00 14", 0),
        (
            "If s = vbNullString Then n = 1",
            "94 08 00 04 00 f5 00 00 00 00 fb 3c 1c 19 00 f5 01 00 00 00 99 08 00 00 00 14",
            0,
        ),
        ("Api vbNullString", "f5 00 00 00 00 0a 00 00 04 00 3c 14", 1),
        ("S2 vbNullString", "f5 00 00 00 00 0a 00 00 04 00 14", 1),
    ] {
        let (data, relocations) = code_of(statement);
        assert_eq!(occurrences(&data, &hex(code)), 1, "{statement}");
        assert_eq!(relocations.len(), empty.len() + entries, "{statement}");
    }
}

/// The statements that name a library constant through its library or type.
#[test]
fn a_qualified_library_constant_in_a_procedure_compiles_as_the_constant() {
    for (qualified, plain) in [
        ("n = VBA.vbInformation", "n = vbInformation"),
        ("n = Constants.vbObjectError", "n = vbObjectError"),
        ("n = VbMsgBoxStyle.vbInformation", "n = vbInformation"),
        ("n = ColorConstants.vbRed", "n = vbRed"),
        ("n = VBRUN.vbRed", "n = vbRed"),
        ("n = VBRUN.ColorConstants.vbRed", "n = vbRed"),
        ("s = VBA.vbCrLf", "s = vbCrLf"),
        ("s = Constants.vbCrLf", "s = vbCrLf"),
        ("s = VBA.vbNullString", "s = vbNullString"),
        ("Api VBA.vbNullString", "Api vbNullString"),
    ] {
        let object = |statement: &str| compile_modules(&[&using("", statement)], &[]);
        let expected = object(plain).expect(plain);
        assert_eq!(object(qualified).expect(qualified), expected, "{qualified}");
    }
}

/// The statements still refused, each with the source text the refusal points at.
#[test]
fn a_statement_with_a_library_constant_that_is_not_compiled_is_refused() {
    for (statement, refused) in [
        // No string at all used as something other than a `String`.
        ("n = vbNullString", "vbNullString"),
        ("Dim v As Variant: v = vbNullString", "vbNullString"),
        ("n = Len(vbNullString)", "vbNullString"),
    ] {
        let text = using("", statement);
        match compile_modules(&[&text], &[]) {
            Err(CompileError::Lower { module, error }) => {
                let span = error.span.expect(statement);
                let at = span.start as usize..(span.start + span.len) as usize;
                assert_eq!(
                    (module.as_str(), format!("{:?}", error.kind), &text[at]),
                    ("Module1", "UnsupportedNode".to_owned(), refused),
                    "{statement}"
                );
            }
            other => panic!("{statement}: {:?}", other.map(|object| object.len())),
        }
    }
}

#[test]
fn a_constant_of_another_module_in_a_procedure_compiles_as_its_value() {
    let constants = "Public Const A As Long = 7\nPublic Const T As String = \"XY\"\n\
                     Public Enum E\n    one = 8\n    two\nEnd Enum\n";
    let caller = |statement: &str| format!("Dim n As Long\nDim s As String\nSub Main()\n    {statement}\nEnd Sub\n");
    for (named, written) in [
        ("n = A", "n = 7&"),
        ("n = Module1.A", "n = 7&"),
        ("n = E.two", "n = 9&"),
        ("n = one", "n = 8&"),
        ("s = T", "s = \"XY\""),
    ] {
        let made = object_of(&[constants, &caller(named)]);
        assert_eq!(made, object_of(&[constants, &caller(written)]), "{named}");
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
