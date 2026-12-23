//! A name that several modules declare publicly, used where none of them is meant.

mod common;

use common::*;
use vb6_compile::CompileError;

/// The refusal of compiling `modules`, as the module and name it gives.
fn outcome(modules: &[&Source]) -> Option<(String, String)> {
    match compile(project(modules.iter().map(|m| m.module()).collect())) {
        Ok(_) => None,
        Err(CompileError::AmbiguousName { module, name }) => Some((module, name)),
        Err(other) => panic!("{other}"),
    }
}

fn used_by_a_third(one: &str, two: &str, three: &str) -> Option<(String, String)> {
    let one = parse("Module1", one);
    let two = parse("Module2", two);
    let three = parse("Module3", three);
    outcome(&[&one, &two, &three])
}

fn ambiguous(module: &str, name: &str) -> Option<(String, String)> {
    Some((module.to_owned(), name.to_owned()))
}

const VARIABLE: &str = "Public x As Long\n";
const PROCEDURE: &str = "Public Sub x()\nEnd Sub\n";
const FUNCTION: &str = "Public Function x() As Long\nEnd Function\n";
const ENUM_MEMBER: &str = "Public Enum E\n    x = 1\nEnd Enum\n";
const OTHER_ENUM_MEMBER: &str = "Public Enum F\n    x = 2\nEnd Enum\n";
const READ: &str = "Sub S()\n    Dim k As Long\n    k = x\nEnd Sub\n";

#[test]
fn a_name_two_other_modules_declare_is_ambiguous() {
    for (one, two) in [
        (VARIABLE, VARIABLE),
        (VARIABLE, PROCEDURE),
        (FUNCTION, FUNCTION),
        (VARIABLE, ENUM_MEMBER),
        (ENUM_MEMBER, FUNCTION),
        (ENUM_MEMBER, OTHER_ENUM_MEMBER),
    ] {
        assert_eq!(used_by_a_third(one, two, READ), ambiguous("Module3", "x"), "{one}{two}");
    }
}

#[test]
fn two_enumerations_of_one_other_module_make_their_member_ambiguous() {
    let both = format!("{ENUM_MEMBER}{OTHER_ENUM_MEMBER}");
    assert_eq!(used_by_a_third(&both, "", READ), ambiguous("Module3", "x"));
}

#[test]
fn a_name_qualified_by_the_project_is_ambiguous_too() {
    let read = "Sub S()\n    Dim k As Long\n    k = Project1.x\nEnd Sub\n";
    assert_eq!(used_by_a_third(VARIABLE, VARIABLE, read), ambiguous("Module3", "x"));
}

#[test]
fn a_type_name_two_other_modules_declare_is_ambiguous() {
    let record = "Public Type R\n    a As Long\nEnd Type\n";
    let read = "Sub S()\n    Dim k As R\nEnd Sub\n";
    assert_eq!(used_by_a_third(record, record, read), ambiguous("Module3", "r"));
}

#[test]
fn a_name_one_module_declares_or_qualifies_is_not_ambiguous() {
    let qualified = "Sub S()\n    Dim k As Long\n    k = Module2.x\nEnd Sub\n";
    let own = format!("Private x As Long\n{READ}");
    let own_public = format!("{VARIABLE}{READ}");
    for (one, two, three) in [
        (VARIABLE, "", READ),
        (VARIABLE, "Private x As Long\n", READ),
        (VARIABLE, VARIABLE, qualified),
        (VARIABLE, VARIABLE, own.as_str()),
        (VARIABLE, VARIABLE, own_public.as_str()),
    ] {
        assert_eq!(used_by_a_third(one, two, three), None, "{one}{two}{three}");
    }
}
