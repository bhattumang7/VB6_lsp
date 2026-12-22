//! Projects a build refuses, and what it writes to the `/out` file.

mod build_support;

use build_support::*;
use vb6_compile::CompileError;
use vb6_make::build::{build, output_name, write_log, BuildError, Unsupported};
use vb6_make::options::Rejection;
use vb6_make::settings::Edition;

const PCODE: &str = "Type=Exe\r\nModule=Module1; Module1.bas\r\nStartup=\"Sub Main\"\r\nCompilationType=-1\r\n";
/// The errors `If Then` with nothing between makes: code, offset, the token
/// expected and the name quoted.
const SYNTAX: [(u32, u32, Option<&str>, Option<&str>); 3] =
    [(40047, 18, Some("expression"), None), (40047, 22, Some("Then"), None), (40082, 23, None, None)];
const MAIN: &str = "Sub Main()\nEnd Sub\n";

fn refused(test: &str, project: &str, module: &str) -> BuildError {
    let folder = Folder::new(test);
    folder.write("p.vbp", project);
    folder.write("Module1.bas", module);
    let error = build(&folder.input("p.vbp")).unwrap_err();
    assert!(!folder.path.join("p.exe").exists());
    error
}

#[test]
fn rejections() {
    let cases = [
        ("no_main", PCODE.to_owned(), "Sub Other()\nEnd Sub\n", Rejection::MissingStartup, "Must have startup form or Sub Main()"),
        ("parameters", PCODE.to_owned(), "Sub Main(a As Long)\nEnd Sub\n", Rejection::MissingStartup, "Must have startup form or Sub Main()"),
        ("retained", format!("{PCODE}Unattended=-1\r\nRetained=1\r\n"), MAIN, Rejection::RetainedNotAllowed, "Retained Project cannot be unloaded."),
        ("library", PCODE.replace("Type=Exe", "Type=OleDll"), MAIN, Rejection::NoCreatableComponent, "No creatable public component detected.\nPress F1 for more information."),
        ("control", PCODE.replace("Type=Exe", "Type=Control"), MAIN, Rejection::NoPublicUserControl, "No public UserControl detected.\nPress F1 for more information."),
    ];
    for (test, project, module, rejection, message) in cases {
        let error = refused(test, &project, module);
        assert_eq!(error.message().as_deref(), Some(message), "{test}");
        assert!(matches!(&error, BuildError::Rejected(r) if *r == rejection), "{test}: {error:?}");
    }
}

#[test]
fn parts_not_built_yet_are_named() {
    let cases = [
        ("form", "Form=frmMain.frm\r\n", Unsupported::Form, "frmMain.frm"),
        ("class", "Class=Thing; Thing.cls\r\n", Unsupported::Class, "Thing"),
        ("user_control", "UserControl=c.ctl\r\n", Unsupported::UserControl, "c.ctl"),
        ("property_page", "PropertyPage=p.pag\r\n", Unsupported::PropertyPage, "p.pag"),
        ("user_document", "UserDocument=d.dob\r\n", Unsupported::UserDocument, "d.dob"),
        ("designer", "Designer=d.dsr\r\n", Unsupported::Designer, "d.dsr"),
        ("component", "Object={00000000-0000-0000-0000-000000000000}#1.0#0; a.ocx\r\n", Unsupported::Component, "a.ocx"),
        ("subproject", "Reference=*\\Aother.vbp\r\n", Unsupported::ProjectReference, "other.vbp"),
        ("switches", "[VBCompiler]\r\nLinkSwitches=/MAP\r\n", Unsupported::LinkSwitches, ""),
    ];
    for (test, line, part, name) in cases {
        let error = refused(test, &format!("{PCODE}{line}"), MAIN);
        match &error {
            BuildError::Unsupported { part: p, name: n } => {
                assert_eq!(*p, part, "{test}");
                assert!(n.ends_with(name), "{test}: {n}");
            }
            other => panic!("{test}: {other:?}"),
        }
        assert_eq!(error.message(), None);
    }
    let native = refused("native", &PCODE.replace("CompilationType=-1", "CompilationType=0"), MAIN);
    assert!(matches!(native, BuildError::Unsupported { part: Unsupported::NativeCode, .. }));
}

#[test]
fn unlicensed_builds_nothing_and_says_that_no_make_is_available() {
    let folder = Folder::new("unlicensed");
    let mut input = folder.input("absent.vbp");
    input.environment.edition = Edition::Unlicensed;
    let error = build(&input).unwrap_err();
    assert!(matches!(error, BuildError::Rejected(Rejection::Unlicensed)));
    assert_eq!(error.message().as_deref(), Some("No make available in the Working Model Edition"));
    assert!(!folder.path.join("absent.exe").exists());
}

#[test]
fn the_log_is_written_over_from_its_start() {
    let folder = Folder::new("log");
    let log = folder.path.join("log.txt");
    let error = BuildError::Rejected(Rejection::MissingSubMain);
    let write = || write_log(&log, Some("p.dll"), Err(&error), encoding_rs::WINDOWS_1252).unwrap();
    let text = "\r\nSub Main() doesn't exist\r\nBuild of 'p.dll' failed.\r\n";
    write();
    assert_eq!(std::fs::read(&log).unwrap(), text.as_bytes());
    std::fs::write(&log, [b'x'; 58]).unwrap();
    write();
    assert_eq!(std::fs::read(&log).unwrap(), format!("{text}xxxx").as_bytes());
    let path = std::path::PathBuf::from("a.exe");
    let in_use = BuildError::Rejected(Rejection::OutputInUse(path.clone()));
    assert_eq!(in_use.message().unwrap(), "Permission denied: 'a.exe'");
    let taken = BuildError::Rejected(Rejection::OutputNameTaken(path));
    assert_eq!(taken.message().unwrap(), "File already exists: 'a.exe'");
}

#[test]
fn conditional_constants_of_the_command_line_replace_the_projects() {
    let folder = Folder::new("constants");
    folder.write("p.vbp", &format!("{PCODE}CondComp=\"HAS = 0\"\r\n"));
    folder.write("Module1.bas", "#If HAS Then\nSub Main()\nEnd Sub\n#End If\n");
    let mut input = folder.input("p.vbp");
    let missing = |result: Result<_, BuildError>| {
        matches!(result, Err(BuildError::Rejected(Rejection::MissingStartup)))
    };
    assert!(missing(build(&input)));
    // Arguments that cannot be read leave the project's in place.
    input.conditional_constants = Some("HAS".into());
    assert!(missing(build(&input)));
    input.conditional_constants = Some("HAS=1".into());
    assert_eq!(build(&input).unwrap(), folder.path.join("p.exe"));
}

#[test]
fn a_name_that_is_not_declared_stops_the_build_in_its_module() {
    let error = refused("undeclared", PCODE, "Option Explicit\nSub Main()\n    missing = 1\nEnd Sub\n");
    assert!(
        matches!(&error, BuildError::Compile(CompileError::Lower { module, .. }) if module == "Module1"),
        "{error:?}"
    );
}

/// The bytes a build's report leaves in a new log file.
fn logged(folder: &Folder, name: Option<&str>, result: Result<(), &BuildError>) -> String {
    let log = folder.path.join("report.txt");
    let _ = std::fs::remove_file(&log);
    write_log(&log, name, result, encoding_rs::WINDOWS_1252).unwrap();
    String::from_utf8(std::fs::read(&log).unwrap()).unwrap()
}

#[test]
fn the_log_says_whether_the_program_was_built() {
    let folder = Folder::new("log_status");
    assert_eq!(logged(&folder, Some("p.exe"), Ok(())), "\r\nBuild of 'p.exe' succeeded.\r\n");
    // A failure without a message of its own.
    let silent = BuildError::ConditionalConstants;
    assert_eq!(logged(&folder, Some("p.exe"), Err(&silent)), "\r\nBuild of 'p.exe' failed.\r\n");
    // A project that cannot be read has no program to name.
    assert_eq!(logged(&folder, None, Err(&silent)), "\r\n");
    let unlicensed = BuildError::Rejected(Rejection::Unlicensed);
    assert_eq!(
        logged(&folder, Some("p.exe"), Err(&unlicensed)),
        "\r\nNo make available in the Working Model Edition\r\nBuild of 'p.exe' failed.\r\n"
    );
}

#[test]
fn the_program_is_named_by_its_file_name() {
    let folder = Folder::new("log_name");
    assert_eq!(output_name(&folder.input("p.vbp")), None);
    for (lines, name) in [
        ("", "p.exe"),
        ("ExeName32=\"Named.exe\"\r\n", "Named.exe"),
        ("ExeName32=\"Named.exe\"\r\nPath32=\"out\"\r\n", "Named.exe"),
    ] {
        folder.write("p.vbp", &format!("{PCODE}{lines}"));
        assert_eq!(output_name(&folder.input("p.vbp")).as_deref(), Some(name), "{lines:?}");
    }
    let mut input = folder.input("p.vbp");
    input.environment.requested_output = Some("asked".into());
    assert_eq!(output_name(&input).as_deref(), Some("asked.exe"));
}

/// A syntax error is found while the modules are read, but is only reported when
/// the program is compiled, after every reason not to start on it.
#[test]
fn errors_in_a_module_come_after_the_reasons_not_to_build() {
    let broken = "Sub Other()\n    If Then\nEnd Sub\n";
    let error = refused("broken_no_main", PCODE, broken);
    assert!(matches!(error, BuildError::Rejected(Rejection::MissingStartup)), "{error:?}");
    let library = PCODE.replace("Type=Exe", "Type=OleDll");
    let error = refused("broken_library", &library, broken);
    assert!(matches!(error, BuildError::Rejected(Rejection::NoCreatableComponent)), "{error:?}");
    let named = "Private Main As Long\nSub Other()\n    If Then\nEnd Sub\n";
    let error = refused("broken_named_main", PCODE, named);
    assert!(matches!(error, BuildError::MainNameTaken), "{error:?}");
    let error = refused("broken", PCODE, "Sub Main()\n    If Then\nEnd Sub\n");
    match &error {
        BuildError::Source { module, errors } => {
            assert_eq!(module, "Module1");
            let found: Vec<_> = errors
                .iter()
                .map(|d| (d.code, d.span.start, d.label, d.subject.as_deref()))
                .collect();
            assert_eq!(found, SYNTAX);
        }
        other => panic!("{other:?}"),
    }
}

/// An error in a module's code has a line of its own in the log, which is not
/// written yet: the file is left alone and the caller is told.
#[test]
fn the_compile_error_line_is_not_written_yet() {
    let folder = Folder::new("log_source");
    let log = folder.path.join("log.txt");
    for module in ["Sub Main()\n    If Then\nEnd Sub\n", "Option Explicit\nSub Main()\n    missing = 1\nEnd Sub\n"] {
        let error = refused("log_source_build", PCODE, module);
        let refusal = write_log(&log, Some("p.exe"), Err(&error), encoding_rs::WINDOWS_1252).unwrap_err();
        assert_eq!(refusal.kind(), std::io::ErrorKind::Unsupported, "{module}");
        assert!(!log.exists(), "{module}");
    }

    let error = BuildError::Compile(CompileError::Binding { module: "Module1".into(), diagnostics: Vec::new() });
    let refusal = write_log(&log, Some("p.exe"), Err(&error), encoding_rs::WINDOWS_1252).unwrap_err();
    assert_eq!(refusal.kind(), std::io::ErrorKind::Unsupported);
    assert!(!log.exists());
}
