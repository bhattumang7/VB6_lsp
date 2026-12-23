//! What a public class declares, as its type library lists it.

mod common;

use common::*;
use vb6_compile::*;
use vb6_typelib::write::{
    Attributes, ClassDeclarations, Parameter, Passing, ProcedureDeclaration, ProcedureKind,
    NamedType, TypeDesc, UserType, UserTypeBody, VariableDeclaration, Visibility,
};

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

const TYPES: [(&str, u16); 11] = [
    ("Integer", 2),
    ("Long", 3),
    ("Single", 4),
    ("Double", 5),
    ("Currency", 6),
    ("Date", 7),
    ("String", 8),
    ("Object", 9),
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
        "x() As Class1",
        "x As New Class1",
        "x As New Collection",
        "x As Colour",
        "x() As Long",
        "x(3) As Long",
        "x() As Object",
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
fn a_private_array_is_listed_as_an_array_of_its_elements() {
    for (name, automation) in TYPES {
        let array = VariableDeclaration {
            ty: TypeDesc::SafeArray(Box::new(TypeDesc::Simple(automation))),
            ..variable("x", Visibility::Private, automation)
        };
        for bounds in ["()", "(3)", "(1 To 2, 3)"] {
            assert_eq!(
                declarations(&format!("Private x{bounds} As {name}\n")).unwrap(),
                std::slice::from_ref(&array),
                "{name}{bounds}"
            );
        }
    }
}

#[test]
fn a_private_fixed_length_string_is_listed_as_a_string() {
    let array = VariableDeclaration {
        ty: TypeDesc::SafeArray(Box::new(TypeDesc::Simple(8))),
        ..variable("a", Visibility::Private, 8)
    };
    assert_eq!(
        declarations("Private s As String * 4\nPrivate a(2) As String * 100\nPublic n As Long\n")
            .unwrap(),
        [variable("s", Visibility::Private, 8), array, variable("n", Visibility::Public, 3)]
    );
    assert_eq!(
        declarations("Private a() As String * 5\n").unwrap(),
        [VariableDeclaration {
            ty: TypeDesc::SafeArray(Box::new(TypeDesc::Simple(8))),
            ..variable("a", Visibility::Private, 8)
        }]
    );
}

#[test]
fn a_private_variable_of_another_type_is_refused() {
    for declaration in [
        "x As Class1",
        "x As New Class1",
        "x As Colour",
        "x() As Class1",
        "x(2) As Colour",
    ] {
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

fn members(body: &str, qualified: bool) -> Result<ClassDeclarations, CompileError> {
    let class = parse("Class1", &format!("Attribute VB_Name = \"Class1\"\n{body}"));
    class_member_declarations(&class.module(), qualified)
}

fn procedure(
    name: &str,
    kind: ProcedureKind,
    visibility: Visibility,
    params: Vec<Parameter>,
) -> ProcedureDeclaration {
    ProcedureDeclaration {
        name: name.to_owned(),
        kind,
        visibility,
        params,
        attributes: Attributes::default(),
    }
}

fn parameter(name: &str, automation: u16, passing: Passing) -> Parameter {
    Parameter {
        name: name.to_owned(),
        ty: TypeDesc::Simple(automation),
        passing,
        optional: false,
        default: None,
        param_array: false,
    }
}

#[test]
fn procedures_are_listed_in_declaration_order_with_their_signatures() {
    let body = "Private hidden As Long\n\
                Public Sub Plain()\nEnd Sub\n\
                Private Sub Take(ByVal a As Integer, s As String, ByRef c As Variant)\nEnd Sub\n\
                Function Twice(ByVal a As Long) As Double\nEnd Function\n\
                Public Property Get Owner() As Object\nEnd Property\n\
                Public Property Let Size(ByVal value As Byte)\nEnd Property\n\
                Public Property Set Owner(value As Object)\nEnd Property\n\
                Private Sub Class_Initialize()\nEnd Sub\n";
    let long = TypeDesc::Simple;
    assert_eq!(
        members(body, false).unwrap(),
        ClassDeclarations {
            variables: vec![variable("hidden", Visibility::Private, 3)],
            procedures: vec![
                procedure("Plain", ProcedureKind::Sub, Visibility::Public, vec![]),
                procedure(
                    "Take",
                    ProcedureKind::Sub,
                    Visibility::Private,
                    vec![
                        parameter("a", 2, Passing::ByVal),
                        parameter("s", 8, Passing::ByRef),
                        parameter("c", 12, Passing::ByRef),
                    ],
                ),
                procedure(
                    "Twice",
                    ProcedureKind::Function(long(5)),
                    Visibility::Public,
                    vec![parameter("a", 3, Passing::ByVal)],
                ),
                procedure("Owner", ProcedureKind::PropertyGet(long(9)), Visibility::Public, vec![]),
                procedure(
                    "Size",
                    ProcedureKind::PropertyLet,
                    Visibility::Public,
                    vec![parameter("value", 17, Passing::ByVal)],
                ),
                procedure(
                    "Owner",
                    ProcedureKind::PropertySet,
                    Visibility::Public,
                    vec![parameter("value", 9, Passing::ByRef)],
                ),
                procedure("Class_Initialize", ProcedureKind::Sub, Visibility::Private, vec![]),
            ],
            events: vec![],
        }
    );
}

#[test]
fn a_procedure_that_is_not_implemented_is_not_listed_but_refused() {
    let module = "Class1".to_owned();
    for (body, qualified) in [
        ("Public Sub Go()\nEnd Sub\n", true),
        ("Public Sub Go(Optional a As Byte = 1)\nEnd Sub\n", false),
    ] {
        match members(body, qualified) {
            Err(CompileError::Unsupported(part)) => {
                assert_eq!(part, Unsupported::ClassMember { module: module.clone() }, "{body}");
            }
            other => panic!("{body}: {other:?}"),
        }
    }
}

#[test]
fn array_parameters_are_declared_as_safe_arrays_passed_by_reference() {
    let declared = members(
        "Public Sub Go(a() As Long, ParamArray rest() As Variant)\nEnd Sub\n",
        false,
    )
    .unwrap();
    let array = |name: &str, automation: u16, param_array: bool| Parameter {
        ty: TypeDesc::SafeArray(Box::new(TypeDesc::Simple(automation))),
        param_array,
        ..parameter(name, automation, Passing::ByRef)
    };
    let params = vec![array("a", 3, false), array("rest", 12, true)];
    let expected = procedure("Go", ProcedureKind::Sub, Visibility::Public, params);
    assert_eq!(declared.procedures, [expected]);
}

const ENUMS: &str = "Public Enum Colour\n    Red\n    Green = 5\n    Blue\nEnd Enum\n\
                     Enum Size\n    Small = -1\nEnd Enum\n\
                     Private Enum Hidden\n    Off\nEnd Enum\n";

fn named(name: NamedType) -> TypeDesc<NamedType> {
    TypeDesc::Named(name)
}

#[test]
fn enum_and_own_class_types_are_listed_by_name_where_other_programs_see_them() {
    let body = format!(
        "{ENUMS}Public c As Colour\nPrivate s As Size\nPrivate h() As Hidden\nPublic o As Class1\n\
         Public Function Turn(ByVal a As Colour, s As Size, o As Class1, l() As colour) As Class1\n\
         End Function\n\
         Public Property Get Tone() As Size\nEnd Property\n\
         Private Sub Inner(h As Hidden, c As Colour)\nEnd Sub\n"
    );
    let colour = || named(NamedType::Enum("Colour".to_owned()));
    let size = || named(NamedType::Enum("Size".to_owned()));
    let own = || named(NamedType::Class("Class1".to_owned()));
    let typed = |name: &str, ty, passing| Parameter { ty, ..parameter(name, 3, passing) };

    let listed = members(&body, false).unwrap();

    assert_eq!(
        listed.variables,
        [
            VariableDeclaration { ty: colour(), ..variable("c", Visibility::Public, 3) },
            variable("s", Visibility::Private, 3),
            VariableDeclaration {
                ty: TypeDesc::SafeArray(Box::new(TypeDesc::Simple(3))),
                ..variable("h", Visibility::Private, 3)
            },
            VariableDeclaration { ty: own(), ..variable("o", Visibility::Public, 9) },
        ]
    );
    assert_eq!(
        listed.procedures,
        [
            procedure(
                "Turn",
                ProcedureKind::Function(own()),
                Visibility::Public,
                vec![
                    typed("a", colour(), Passing::ByVal),
                    typed("s", size(), Passing::ByRef),
                    typed("o", own(), Passing::ByRef),
                    typed("l", TypeDesc::SafeArray(Box::new(colour())), Passing::ByRef),
                ],
            ),
            procedure("Tone", ProcedureKind::PropertyGet(size()), Visibility::Public, vec![]),
            procedure(
                "Inner",
                ProcedureKind::Sub,
                Visibility::Private,
                vec![
                    parameter("h", 3, Passing::ByRef),
                    parameter("c", 3, Passing::ByRef),
                ],
            ),
        ]
    );
}

#[test]
fn a_private_enum_is_refused_as_the_type_of_what_is_public() {
    let module = "Class1".to_owned();
    for declaration in [
        "Public h As Hidden\n",
        "Public Sub Go(h As Hidden)\nEnd Sub\n",
        "Public Sub Go(h() As Hidden)\nEnd Sub\n",
        "Public Function Go() As Hidden\nEnd Function\n",
        "Public Property Get Go() As Hidden\nEnd Property\n",
    ] {
        let found = members(&format!("{ENUMS}{declaration}"), false);
        let module = module.clone();
        assert!(
            matches!(
                &found,
                Err(CompileError::Unsupported(part))
                    if *part == Unsupported::ClassMember { module: module.clone() }
            ),
            "{declaration}: {found:?}"
        );
    }
}

fn enum_types(body: &str) -> Result<Vec<UserType>, CompileError> {
    let class = parse("Class1", &format!("Attribute VB_Name = \"Class1\"\n{body}"));
    class_enum_types(&class.module())
}

#[test]
fn the_public_enums_are_declared_in_order_with_their_values() {
    let declared = |name: &str, members: &[(&str, i32)]| UserType {
        name: name.to_owned(),
        id: None,
        body: UserTypeBody::Enum(
            members.iter().map(|&(name, value)| (name.to_owned(), value)).collect(),
        ),
    };
    assert_eq!(
        enum_types(ENUMS).unwrap(),
        [
            declared("Colour", &[("Red", 0), ("Green", 5), ("Blue", 6)]),
            declared("Size", &[("Small", -1)]),
        ]
    );
    assert_eq!(enum_types("").unwrap(), []);
}

#[test]
fn a_public_type_in_a_class_is_refused() {
    let found = enum_types("Public Type Pair\n    a As Long\nEnd Type\n");
    assert!(matches!(
        found,
        Err(CompileError::Unsupported(Unsupported::ClassMember { .. }))
    ));
}
