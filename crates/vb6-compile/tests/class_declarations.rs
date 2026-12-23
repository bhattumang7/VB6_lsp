//! What a public class declares, as its type library lists it.

mod common;

use common::*;
use vb6_compile::*;
use vb6_typelib::write::{Attributes, TypeDesc, VariableDeclaration, Visibility};

fn declarations(body: &str) -> Result<Vec<VariableDeclaration>, CompileError> {
    let class = parse("Class1", &format!("Attribute VB_Name = \"Class1\"\n{body}"));
    class_variable_declarations(&class.module())
}

fn variable(name: &str, visibility: Visibility, automation: u16) -> VariableDeclaration {
    VariableDeclaration {
        name: name.to_owned(),
        visibility,
        ty: TypeDesc::Simple(automation),
        with_events: false,
        attributes: Attributes::default(),
    }
}

fn refused(body: &str) -> Unsupported {
    match declarations(body) {
        Err(CompileError::Unsupported(part)) => part,
        other => panic!("{body}: {other:?}"),
    }
}

const TYPES: [(&str, u16); 10] = [
    ("Integer", 2),
    ("Long", 3),
    ("Single", 4),
    ("Double", 5),
    ("Currency", 6),
    ("Date", 7),
    ("String", 8),
    ("Boolean", 11),
    ("Variant", 12),
    ("Byte", 17),
];

#[test]
fn every_simple_type_has_its_automation_type() {
    for (name, automation) in TYPES {
        assert_eq!(
            declarations(&format!("Public a As {name}\nPrivate n As {name}\n")).unwrap(),
            [
                variable("a", Visibility::Public, automation),
                variable("n", Visibility::Private, automation),
            ],
            "{name}"
        );
    }
}

#[test]
fn all_variables_are_listed_in_declaration_order() {
    assert_eq!(declarations("").unwrap(), []);
    assert_eq!(
        declarations("Dim c, n As Long\nPublic a\nPrivate o As Object\n").unwrap(),
        [
            variable("c", Visibility::Private, 12),
            variable("n", Visibility::Private, 3),
            variable("a", Visibility::Public, 12),
            variable("o", Visibility::Private, 9),
        ]
    );
    assert_eq!(
        declarations("Public a\n").unwrap(),
        [variable("a", Visibility::Public, 12)]
    );
}

#[test]
fn a_public_variable_of_another_type_is_refused() {
    for declaration in [
        "x As Object",
        "x As Class1",
        "x As New Class1",
        "x As Colour",
        "x() As Long",
        "x(3) As Long",
        "x As String * 4",
    ] {
        let (module, name) = ("Class1".to_owned(), "x".to_owned());
        assert_eq!(
            refused(&format!("Public {declaration}\n")),
            Unsupported::PublicClassVariable { module, name },
            "{declaration}"
        );
    }
}

#[test]
fn a_private_variable_of_another_type_is_refused() {
    for declaration in ["x As Class1", "x As Colour", "x() As Long", "x As String * 4"] {
        let (module, name) = ("Class1".to_owned(), "x".to_owned());
        assert_eq!(
            refused(&format!("Private {declaration}\n")),
            Unsupported::PublicClassPrivateVariable { module, name },
            "{declaration}"
        );
    }
}

#[test]
fn a_def_type_statement_beside_variables_is_refused() {
    for body in ["DefInt A-Z\nPublic a\n", "DefLng A-Z\nPrivate n As Long\n"] {
        let module = "Class1".to_owned();
        assert_eq!(refused(body), Unsupported::PublicClassDefType { module }, "{body}");
    }
    assert_eq!(declarations("DefInt A-Z\n").unwrap(), []);
}
