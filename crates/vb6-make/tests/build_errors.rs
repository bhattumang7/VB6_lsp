//! Projects a build refuses, and what it writes to the `/out` file.

mod build_support;

use build_support::*;
use vb6_compile::CompileError;
use vb6_make::build::{build, write_log, BuildError, Unsupported};
use vb6_make::options::Rejection;
use vb6_make::settings::Edition;

const PCODE: &str = "Type=Exe\r\nModule=Module1; Module1.bas\r\nStartup=\"Sub Main\"\r\nCompilationType=-1\r\n";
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
        ("increment", "AutoIncrementVer=1\r\n", Unsupported::AutoIncrement, ""),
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
    let private = refused("private", PCODE, "Private Sub Main()\nEnd Sub\n");
    assert!(matches!(private, BuildError::Unsupported { part: Unsupported::SubMain, ref name } if name == "Module1"));
}

#[test]
fn unlicensed_writes_nothing() {
    let folder = Folder::new("unlicensed");
    let mut input = folder.input("absent.vbp");
    input.environment.edition = Edition::Unlicensed;
    let error = build(&input).unwrap_err();
    assert!(matches!(error, BuildError::Rejected(Rejection::Unlicensed)));
    let log = folder.path.join("log.txt");
    write_log(&log, &error, encoding_rs::WINDOWS_1252).unwrap();
    assert!(!log.exists());
}

#[test]
fn the_log_is_written_over_from_its_start() {
    let folder = Folder::new("log");
    let log = folder.path.join("log.txt");
    let error = BuildError::Rejected(Rejection::MissingSubMain);
    write_log(&log, &error, encoding_rs::WINDOWS_1252).unwrap();
    assert_eq!(std::fs::read(&log).unwrap(), b"\r\nSub Main() doesn't exist\r\n");
    std::fs::write(&log, [b'x'; 32]).unwrap();
    write_log(&log, &error, encoding_rs::WINDOWS_1252).unwrap();
    assert_eq!(std::fs::read(&log).unwrap(), b"\r\nSub Main() doesn't exist\r\nxxxx");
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
