//! Which `Sub Main` a program starts with.

mod build_support;

use build_support::*;
use vb6_make::build::{build, BuildError, Unsupported};
use vb6_make::options::Rejection;

/// Builds a project of the given standard modules, named `Module1` onwards.
fn run(test: &str, project: &str, modules: &[&str]) -> (Folder, Result<std::path::PathBuf, BuildError>) {
    let folder = Folder::new(test);
    let mut file = String::from("Type=Exe\r\nCompilationType=-1\r\n");
    file.push_str(project);
    for (index, source) in modules.iter().enumerate() {
        let name = format!("Module{}", index + 1);
        file.push_str(&format!("Module={name}; {name}.bas\r\n"));
        folder.write(&format!("{name}.bas"), &format!("Attribute VB_Name = \"{name}\"\n{source}"));
    }
    folder.write("p.vbp", &file);
    let result = build(&folder.input("p.vbp"));
    assert_eq!(folder.path.join("p.exe").exists(), result.is_ok(), "{test}");
    (folder, result)
}

fn failure(test: &str, project: &str, modules: &[&str]) -> (Option<String>, BuildError) {
    let error = run(test, project, modules).1.unwrap_err();
    (error.message(), error)
}

/// The number of the module whose stub the header names as the start.
fn starts_in(folder: &Folder) -> u32 {
    let image = Image::read(&std::fs::read(folder.path.join("p.exe")).unwrap());
    let header = dword(image.at(image.entry, 5), 1);
    let record = image.at(header, 0x78);
    let stub = image.at(dword(record, 0x2C), 12);
    let object_information = image.dword(dword(stub, 1));
    u32::from(word(image.at(object_information + 2, 2), 0))
}

const MAIN: &str = "Sub Main()\nEnd Sub\n";
const OTHER: &str = "Sub Other()\nEnd Sub\n";

#[test]
fn a_private_sub_main_starts_the_program() {
    let (folder, result) =
        run("private_main", "Startup=\"Sub Main\"\r\n", &[OTHER, "Private Sub mAIN()\nEnd Sub\n"]);
    result.unwrap();
    assert_eq!(starts_in(&folder), 1);
}

#[test]
fn a_startup_name_that_is_no_form_leaves_sub_main() {
    for (test, line) in [("unknown_form", "Startup=\"frmGone\"\r\n"), ("none", "Startup=\"(None)\"\r\n"), ("absent", "")] {
        let (folder, result) = run(test, line, &[MAIN]);
        result.unwrap();
        assert_eq!(starts_in(&folder), 0, "{test}");
    }
}

#[test]
fn no_parameterless_sub_is_no_sub_main() {
    let cases = [
        ("startup_none", OTHER),
        ("startup_function", "Function Main() As Long\nEnd Function\n"),
        ("startup_parameters", "Private Sub Main(a As Long)\nEnd Sub\n"),
    ];
    for (test, source) in cases {
        let (message, error) = failure(test, "", &[source]);
        assert_eq!(message.as_deref(), Some("Must have startup form or Sub Main()"), "{test}");
        assert!(matches!(error, BuildError::Rejected(Rejection::MissingStartup)), "{test}: {error:?}");
    }
}

#[test]
fn only_one_declaration_may_be_named_main() {
    let cases: [(&str, &[&str], &str); 4] = [
        ("two_subs", &[MAIN, "Private Sub MAIN()\nEnd Sub\n"], "MAIN"),
        ("sub_and_function", &["Function main()\nEnd Function\n", OTHER, MAIN], "Main"),
        ("sub_and_variable", &[MAIN, "Private mAin As Long\n"], "mAin"),
        ("variable_and_sub", &["Public main As Long\n", MAIN], "Main"),
    ];
    for (test, modules, spelling) in cases {
        let (message, error) = failure(test, "", modules);
        assert_eq!(message, Some(format!("Ambiguous name detected: {spelling}")), "{test}: {error:?}");
        assert!(matches!(&error, BuildError::AmbiguousName(n) if n == spelling), "{test}: {error:?}");
        assert_eq!(error.to_string(), format!("Ambiguous name detected: {spelling}"));
    }
}

#[test]
fn a_module_declaring_main_twice_has_an_error() {
    let (message, error) = failure("twice_in_one", "", &["Sub Main()\nEnd Sub\nSub maiN(a)\nEnd Sub\n"]);
    assert_eq!(message.as_deref(), Some("Ambiguous name detected: maiN"));
    assert!(matches!(&error, BuildError::AmbiguousName(name) if name == "maiN"), "{error:?}");
}

#[test]
fn main_as_something_else() {
    for (test, project, source) in [
        ("variable", "", "Private Main As Long\n"),
        ("constant", "", "Public Const Main = 1\n"),
        ("project", "Name=\"Main\"\r\n", MAIN),
    ] {
        let (message, error) = failure(test, project, &[source]);
        assert_eq!(message.as_deref(), Some("Main can't be module, type, project, or form name"), "{test}");
        assert!(matches!(error, BuildError::MainNameTaken), "{test}: {error:?}");
    }
    let folder = Folder::new("module_named_main");
    folder.write("p.vbp", "Type=Exe\r\nModule=Main; Main.bas\r\nCompilationType=-1\r\n");
    folder.write("Main.bas", "Attribute VB_Name = \"main\"\nSub Main()\nEnd Sub\n");
    let error = build(&folder.input("p.vbp")).unwrap_err();
    assert!(matches!(error, BuildError::MainNameTaken), "{error:?}");
}

#[test]
fn a_property_named_main_is_refused_where_it_is_met() {
    // The modules are looked through in order, up to the first failure.
    let property = "Property Get Main() As Long\nEnd Property\n";
    for (test, modules) in [("property", &[property][..]), ("sub_then_property", &[MAIN, property][..])] {
        let (message, error) = failure(test, "", modules);
        assert_eq!(message.as_deref(), Some("Invalid use of property"), "{test}");
        assert!(matches!(error, BuildError::InvalidUseOfProperty), "{test}: {error:?}");
    }
    let (_, error) = failure("subs_then_property", "", &[MAIN, MAIN, property]);
    assert!(matches!(error, BuildError::AmbiguousName(_)), "{error:?}");
}

#[test]
fn a_declare_statement_named_main_is_not_built_yet() {
    let (message, error) =
        failure("declared", "", &["Private Declare Sub Main Lib \"kernel32\" ()\n"]);
    assert_eq!(message, None);
    assert!(
        matches!(&error, BuildError::Unsupported { part: Unsupported::DeclaredSubMain, name } if name == "Module1"),
        "{error:?}"
    );
}

#[test]
fn other_reasons_to_refuse_come_first() {
    let (_, error) = failure("retained_first", "Unattended=-1\r\nRetained=1\r\n", &[MAIN, MAIN]);
    assert!(matches!(error, BuildError::Rejected(Rejection::RetainedNotAllowed)), "{error:?}");
}
