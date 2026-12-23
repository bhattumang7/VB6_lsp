//! Declarations that name something of a module listed later.

mod common;

use common::*;
use vb6_compile::*;

const SHARED: &str = "Public Const N = 3\nPublic Enum E\n    one\nEnd Enum\nPublic v As Long\n";

const REFERRING: [&str; 9] = [
    "Const M = N + 1\n",
    "Const M = E.one\n",
    "Const M = Module2.N\n",
    "Const M = Module2.E.one\n",
    "Enum F\n    x = N\nEnd Enum\n",
    "Enum F\n    x = one\nEnd Enum\n",
    "Sub S(Optional p As Long = N)\nEnd Sub\n",
    "Sub S(Optional p As Long = one)\nEnd Sub\n",
    "Declare Sub B Lib \"k\" (Optional p As Long = N)\n",
];

#[test]
fn a_declaration_naming_a_constant_of_a_later_module_is_refused() {
    for text in REFERRING {
        let first = parse("Module1", text);
        let second = parse("Module2", SHARED);
        let refused = compile(project(vec![first.module(), second.module()]));
        let Err(CompileError::Unsupported(part)) = refused else { panic!("{text}: {refused:?}") };
        assert_eq!(part, Unsupported::ModuleOrder { module: "Module1".to_owned() }, "{text}");
    }
}

#[test]
fn a_declaration_may_name_a_constant_of_an_earlier_module() {
    for text in REFERRING {
        let first = parse("Module2", SHARED);
        let second = parse("Module1", text);
        let compiled = compile(project(vec![first.module(), second.module()]));
        assert!(compiled.is_ok(), "{text}: {compiled:?}");
    }
}

/// Only what is declared counts: a procedure body may name a later module's constant.
#[test]
fn a_body_may_name_a_constant_of_a_later_module() {
    let first = parse("Module1", "Public M As Long\nSub S()\n    M = N\nEnd Sub\n");
    let second = parse("Module2", SHARED);
    let compiled = compile(project(vec![first.module(), second.module()]));
    assert!(compiled.is_ok(), "{compiled:?}");
}

#[test]
fn a_class_naming_a_later_class_is_refused() {
    let class = |name: &str, text: &str| {
        format!(
            "Attribute VB_Name = \"{name}\"\nAttribute VB_GlobalNameSpace = False\n\
             Attribute VB_Creatable = True\nAttribute VB_PredeclaredId = False\n\
             Attribute VB_Exposed = False\n{text}"
        )
    };
    let at = |module: usize| ClassModule {
        module,
        identity: ClassIdentity { build_id: [module as u8; 16], interface_id: [0xB2; 16] },
        has_qualified_procedures: false,
    };
    for text in ["Public c As Class2\n", "Public c As New Class2\n"] {
        let (one, two) = (class("Class1", text), class("Class2", ""));
        let one = parse("Class1", &one);
        let two = parse("Class2", &two);
        let refused = compile_project_with_classes(
            project(vec![one.module(), two.module()]),
            &[at(0), at(1)],
            start,
            b"a.obj",
            0x1234_5678,
        );
        let Err(CompileError::Unsupported(part)) = refused else { panic!("{text}: {refused:?}") };
        assert_eq!(part, Unsupported::ModuleOrder { module: "Class1".to_owned() }, "{text}");
    }
}
