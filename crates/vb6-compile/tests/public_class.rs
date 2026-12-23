//! Public classes of an in-process server.

mod common;

use common::*;
use vb6_compile::*;

fn class_text(creatable: &str, exposed: &str, body: &str) -> String {
    format!(
        "Attribute VB_Name = \"Class1\"\n\
         Attribute VB_GlobalNameSpace = False\n\
         Attribute VB_Creatable = {creatable}\n\
         Attribute VB_PredeclaredId = False\n\
         Attribute VB_Exposed = {exposed}\n{body}"
    )
}

fn compiled(class: &str, in_process: bool) -> Result<Object, CompileError> {
    let class = parse("Class1", class);
    let mut project = project(vec![class.module()]);
    project.facts.table_option = in_process;
    let identity = ClassIdentity { build_id: [0xA1; 16], interface_id: [0xB2; 16] };
    let bytes = compile_project_with_classes(
        project,
        &[ClassModule { module: 0, identity, has_qualified_procedures: false }],
        start,
        b"a.obj",
        0x1234_5678,
    )?;
    Ok(read(&bytes))
}

fn refusal(class: &str, in_process: bool) -> Unsupported {
    match compiled(class, in_process) {
        Err(CompileError::Unsupported(part)) => part,
        other => panic!("{class}: {:?}", other.map(|_| "compiled")),
    }
}

/// Where the two sections differ, with what each has there.
fn differences(left: &Object, right: &Object) -> Vec<(usize, u8, u8)> {
    let (left, right) = (&left.section(".text").data, &right.section(".text").data);
    assert_eq!(left.len(), right.len());
    (0..left.len())
        .filter(|&at| left[at] != right[at])
        .map(|at| (at, left[at], right[at]))
        .collect()
}

/// Offsets of the second byte of the descriptor's flags and of the creatable byte of the
/// private object, in the program of one empty class.
fn places(object: &Object) -> (usize, usize) {
    let text = &object.section(".text").data;
    let flags = 0x0011_8003u32.to_le_bytes();
    let public = 0x0011_8803u32.to_le_bytes();
    let found: Vec<usize> = (0..text.len() - 3)
        .filter(|&at| text[at..at + 4] == flags || text[at..at + 4] == public)
        .collect();
    assert_eq!(found.len(), 1, "one descriptor");
    (found[0] + 1, text.len() - 3)
}

#[test]
fn a_public_class_is_marked_in_its_descriptor_alone() {
    let private = compiled(&class_text("True", "False", ""), true).unwrap();
    let public = compiled(&class_text("True", "True", ""), true).unwrap();
    let (flags, creatable) = places(&private);
    assert_eq!(differences(&private, &public), [(flags, 0x80, 0x88)]);
    assert_eq!(public.section(".text").data[creatable], 1);
    let relocated = |object: &Object| {
        relocations(object.section(".text"))
            .into_iter()
            .map(|(at, target)| (at, target.to_owned()))
            .collect::<Vec<_>>()
    };
    assert_eq!(relocated(&private), relocated(&public));
}

#[test]
fn a_public_class_that_cannot_be_created_says_so_in_its_private_object() {
    let creatable = compiled(&class_text("True", "True", ""), true).unwrap();
    let other = compiled(&class_text("False", "True", ""), true).unwrap();
    let (_, at) = places(&creatable);
    assert_eq!(differences(&creatable, &other), [(at, 1, 0)]);
}

#[test]
fn the_last_exposed_attribute_decides() {
    let public = compiled(&class_text("True", "True", ""), true).unwrap();
    let again = compiled(
        &class_text("True", "False", "Attribute VB_Exposed = -1\n"),
        true,
    )
    .unwrap();
    assert_eq!(differences(&public, &again), []);
    let private = compiled(&class_text("True", "False", ""), true).unwrap();
    let back = compiled(
        &class_text("True", "True", "Attribute VB_Exposed = 0\n"),
        true,
    )
    .unwrap();
    assert_eq!(differences(&private, &back), []);
}

#[test]
fn a_public_class_may_hold_options() {
    let options = "Option Explicit\nOption Base 1\nDefLng A-Z\n";
    assert!(compiled(&class_text("True", "True", options), true).is_ok());
}

/// A public class differs from the private one that declares the same in its descriptor alone.
#[test]
fn the_variables_of_a_public_class_are_compiled_as_those_of_a_private_one() {
    let body = "Public a As Long, b As String\nPrivate c As Object\nDim d As Byte\n\
                Public e As Variant\nPublic o As Object\nPrivate f() As Long\n\
                Private g(3) As Object\nPrivate s As String * 4\nPrivate t(1 To 2) As String * 3\n";
    let private = compiled(&class_text("True", "False", body), true).unwrap();
    let public = compiled(&class_text("True", "True", body), true).unwrap();
    let changed = differences(&private, &public);
    assert_eq!(changed.len(), 1, "{changed:?}");
    assert_eq!((changed[0].1, changed[0].2), (0x80, 0x88));
    assert_eq!(
        relocations(private.section(".text")),
        relocations(public.section(".text"))
    );
}

#[test]
fn only_an_in_process_server_holds_a_public_class() {
    let module = "Class1".to_owned();
    assert_eq!(
        refusal(&class_text("True", "True", ""), false),
        Unsupported::ClassAttribute { module, attribute: "VB_Exposed".to_owned() }
    );
}

#[test]
fn a_public_class_has_no_global_name_space_or_predeclared_instance() {
    for attribute in ["VB_GlobalNameSpace", "VB_PredeclaredId"] {
        let text = class_text("True", "True", &format!("Attribute {attribute} = True\n"));
        let module = "Class1".to_owned();
        assert_eq!(
            refusal(&text, true),
            Unsupported::ClassAttribute { module, attribute: attribute.to_owned() }
        );
    }
}

#[test]
fn documentation_does_not_change_the_program() {
    let plain = compiled(&class_text("True", "True", ""), true).unwrap();
    for body in [
        "Attribute VB_Description = \"About\"\n",
        "Attribute VB_HelpID = 12\n",
        "Attribute VB_HelpID = -1\n",
        "Attribute VB_Description = \"\"\nAttribute VB_HelpID = 0\n",
    ] {
        let documented = compiled(&class_text("True", "True", body), true).unwrap();
        assert_eq!(differences(&plain, &documented), [], "{body}");
    }
}

#[test]
fn documentation_in_another_form_is_refused() {
    let refused = |text: String, attribute: &str| {
        let (module, attribute) = ("Class1".to_owned(), attribute.to_owned());
        assert_eq!(refusal(&text, true), Unsupported::ClassAttribute { module, attribute });
    };
    refused(class_text("True", "True", "Attribute VB_Description = 1\n"), "VB_Description");
    refused(class_text("True", "True", "Attribute VB_HelpID = \"1\"\n"), "VB_HelpID");
    refused(class_text("True", "True", "Attribute VB_HelpID = True\n"), "VB_HelpID");
    // The order of the attributes does not matter.
    let text = "Attribute VB_Description = \"About\"\n".to_owned() + &class_text("True", "True", "");
    assert!(compiled(&text, true).is_ok());
}

/// Every kind of procedure a class can hold, beside a `Public` variable.
const PROCEDURES: &str = "Public Total As Long\n\
    Public Sub Plain()\nEnd Sub\n\
    Private Sub Hidden(a As Long)\nEnd Sub\n\
    Public Sub Take(ByVal a As Integer, b As String, ByVal c As Object, d As Variant)\nEnd Sub\n\
    Public Function Twice(ByVal a As Long) As Long\n    Twice = a + a\nEnd Function\n\
    Public Property Get Size() As Long\n    Size = Total\nEnd Property\n\
    Public Property Let Size(ByVal value As Long)\n    Total = value\nEnd Property\n\
    Public Property Set Owner(value As Object)\nEnd Property\n\
    Private Sub Class_Initialize()\n    Total = 1\nEnd Sub\n\
    Private Sub Class_Terminate()\nEnd Sub\n";

#[test]
fn the_procedures_of_a_public_class_are_compiled_as_those_of_a_private_one() {
    let arrays = "Public Sub Take(a() As Long, b() As Object)\nEnd Sub\n";
    let own = "Public Enum E\n    A\nEnd Enum\n\
               Public Function Go(ByVal a As E, b As Class1, c() As Class1) As Class1\n\
               End Function\n";
    for body in ["Public Sub Plain()\nEnd Sub\n", PROCEDURES, arrays, own] {
        let private = compiled(&class_text("True", "False", body), true).unwrap();
        let public = compiled(&class_text("True", "True", body), true).unwrap();
        let changed = differences(&private, &public);
        assert_eq!(changed.len(), 1, "{body}: {changed:?}");
        assert_eq!((changed[0].1, changed[0].2), (0x80, 0x88), "{body}");
        assert_eq!(private.sections.len(), public.sections.len(), "{body}");
        for (left, right) in private.sections.iter().zip(&public.sections) {
            assert_eq!(left.name, right.name, "{body}");
            // The resources of the two differ: only a public class lists its interface there.
            if left.name.starts_with(".rsrc") {
                continue;
            }
            if left.name != ".text" {
                assert_eq!(left.data, right.data, "{body}: {}", left.name);
            }
            assert_eq!(left.relocations, right.relocations, "{body}: {}", left.name);
        }
    }
}

#[test]
fn what_a_private_class_refuses_of_a_procedure_a_public_one_refuses_too() {
    for body in [
        "Public Sub Go(Optional ByVal a As Byte = 1)\nEnd Sub\n",
        "Public Sub Go()\nDim o As Class1\nEnd Sub\n",
        "Public Sub Class_Initialize()\nEnd Sub\n",
        "Public Sub Go()\nAttribute Go.VB_UserMemId = 0\nEnd Sub\n",
    ] {
        let module = "Class1".to_owned();
        assert_eq!(
            refusal(&class_text("True", "True", body), true),
            Unsupported::ClassMember { module },
            "{body}"
        );
    }
}

#[test]
fn the_code_of_a_param_array_procedure_is_refused() {
    let body = "Public Sub Go(ParamArray a() As Variant)\nEnd Sub\n";
    let refused = compiled(&class_text("True", "True", body), true);
    assert!(
        matches!(&refused, Err(CompileError::Lower { module, .. }) if module == "Class1"),
        "{:?}",
        refused.map(|_| "compiled")
    );
}
