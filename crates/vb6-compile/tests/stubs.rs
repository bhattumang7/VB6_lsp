use vb6_compile::{is_startup_procedure, procedure_stub, ProcedureKind};
use vb6_image::{Body, ProcCode};
use vb6_object::SectionId;

const CODE: ProcCode = ProcCode { section: SectionId::UNINITIALIZED, code_len: 0x24 };

fn name_of(procedure: &str, kind: ProcedureKind) -> String {
    let record = procedure_stub("Module1", procedure, kind, CODE);
    match record.body {
        Body::ProcStub { len, proc } => assert_eq!((len, proc), (0x0F, CODE)),
        other => panic!("not a stub: {other:?}"),
    }
    record.name.expect("a stub is named")
}

#[test]
fn the_name_tells_the_module_and_the_kind() {
    assert_eq!(name_of("Main", ProcedureKind::Sub), "?Main@Module1@@AAGXXZ");
    assert_eq!(name_of("F", ProcedureKind::Function), "?F@Module1@@AAGXXZ");
    assert_eq!(name_of("P", ProcedureKind::PropertyGet), "?P__Get@Module1@@AAGXXZ");
    assert_eq!(name_of("P", ProcedureKind::PropertyLet), "?P__Let@Module1@@AAGXXZ");
    assert_eq!(name_of("P", ProcedureKind::PropertySet), "?P__Set@Module1@@AAGXXZ");
}

#[test]
fn a_long_name_is_cut_at_511_characters() {
    let long = "a".repeat(600);
    assert_eq!(name_of(&long, ProcedureKind::Sub), format!("?{}", "a".repeat(510)));
}

#[test]
fn a_parameterless_sub_main_starts_the_program() {
    assert!(is_startup_procedure("Main", ProcedureKind::Sub, 0));
    assert!(is_startup_procedure("mAIN", ProcedureKind::Sub, 0));
    assert!(!is_startup_procedure("Main", ProcedureKind::Sub, 1));
    assert!(!is_startup_procedure("Main2", ProcedureKind::Sub, 0));
    assert!(!is_startup_procedure("Main", ProcedureKind::PropertyGet, 0));
    assert!(!is_startup_procedure("Main", ProcedureKind::PropertyLet, 0));
    assert!(!is_startup_procedure("Main", ProcedureKind::PropertySet, 0));
    assert!(!is_startup_procedure("Other", ProcedureKind::Function, 0));
}

#[test]
#[should_panic(expected = "which result types let a Function named Main start the program")]
fn a_function_named_main_is_not_supported() {
    is_startup_procedure("Main", ProcedureKind::Function, 0);
}
