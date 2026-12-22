//! Projects that raise their revision: the project file a build saves.

mod build_support;

use std::fs;

use build_support::*;
use vb6_make::build::{build_reporting, BuildError, BuildInput, BuildReport, Unsupported};
use vb6_make::options::Rejection;

const MAIN: &str = "Attribute VB_Name = \"Start\"\nSub Main()\nEnd Sub\n";

/// The settings every saved file here has after `ServerSupportFiles`.
const TAIL: [&str; 17] = [
    "CompilationType=-1",
    "OptimizationType=0",
    "FavorPentiumPro(tm)=0",
    "CodeViewDebugInfo=0",
    "NoAliasing=0",
    "BoundsCheck=0",
    "OverflowCheck=0",
    "FlPointCheck=0",
    "FDIVCheck=0",
    "UnroundedFP=0",
    "StartMode=0",
    "Unattended=0",
    "Retained=0",
    "ThreadPerObject=0",
    "MaxNumberOfThreads=1",
    "",
    "",
];

fn project(extra: &str) -> String {
    format!(
        "Type=Exe\r\nModule=Module1; Module1.bas\r\nName=\"Prog\"\r\nCompilationType=-1\r\n\
         AutoIncrementVer=1\r\nRevisionVer=4\r\n{extra}"
    )
}

/// The file a project made by [`project`] with nothing extra is saved as.
fn saved(revision: u32) -> String {
    text(&[
        "Type=Exe",
        "Module=Start; Module1.bas",
        "Startup=\"Sub Main\"",
        "Command32=\"\"",
        "Name=\"Prog\"",
        "HelpContextID=\"0\"",
        "CompatibleMode=\"0\"",
        "MajorVer=1",
        "MinorVer=0",
        &format!("RevisionVer={revision}"),
        "AutoIncrementVer=1",
        "ServerSupportFiles=0",
    ])
}

fn text(head: &[&str]) -> String {
    let lines = head.iter().chain(TAIL.iter().filter(|line| !line.is_empty()));
    lines.map(|line| format!("{line}\r\n")).collect()
}

fn folder(test: &str, project: &str, module: &str) -> Folder {
    let folder = Folder::new(test);
    folder.write("p.vbp", project);
    folder.write("Module1.bas", module);
    folder
}

fn run(folder: &Folder, input: &BuildInput) -> (BuildReport, String) {
    let report = build_reporting(input);
    assert!(report.save_error.is_none(), "{:?}", report.save_error);
    (report, fs::read_to_string(folder.path.join("p.vbp")).unwrap())
}

#[test]
fn a_successful_build_raises_the_revision() {
    let folder = folder("inc_ok", &project("Unknown=1\r\n"), MAIN);
    // A setting that is not known stops the project from loading.
    let (report, file) = run(&folder, &folder.input("p.vbp"));
    assert!(matches!(report.result, Err(BuildError::Read { .. })));
    assert_eq!(file, project("Unknown=1\r\n"));

    folder.write("p.vbp", &project(""));
    let (report, file) = run(&folder, &folder.input("p.vbp"));
    assert_eq!(report.result.unwrap(), folder.path.join("p.exe"));
    assert_eq!(file, saved(5));
    let (_, file) = run(&folder, &folder.input("p.vbp"));
    assert_eq!(file, saved(6));
}

#[test]
fn the_highest_revision_stays() {
    let folder = folder("inc_top", &project("RevisionVer=9999\r\n"), MAIN);
    let (report, file) = run(&folder, &folder.input("p.vbp"));
    assert!(report.result.is_ok());
    assert_eq!(file, saved(9999));
}

#[test]
fn a_project_without_auto_increment_is_left_alone() {
    let source = project("AutoIncrementVer=0\r\n");
    let folder = folder("inc_off", &source, MAIN);
    let (report, file) = run(&folder, &folder.input("p.vbp"));
    assert!(report.result.is_ok());
    assert_eq!(file, source);
}

#[test]
fn failures_from_the_startup_object_on_save_the_same_revision() {
    let cases = [
        ("inc_no_main", "Attribute VB_Name = \"Start\"\nSub Other()\nEnd Sub\n"),
        ("inc_syntax", "Attribute VB_Name = \"Start\"\nSub Main()\nIf Then\nEnd Sub\n"),
        ("inc_taken", "Attribute VB_Name = \"Start\"\nSub Main()\nEnd Sub\nDim Main\n"),
    ];
    for (test, module) in cases {
        let folder = folder(test, &project(""), module);
        let (report, file) = run(&folder, &folder.input("p.vbp"));
        assert!(report.result.is_err(), "{test}");
        assert_eq!(file, saved(4), "{test}");
    }
}

#[test]
fn a_project_rejected_before_that_is_not_saved() {
    let source = project("Unattended=-1\r\nRetained=1\r\n");
    let folder = folder("inc_rejected", &source, MAIN);
    let (report, file) = run(&folder, &folder.input("p.vbp"));
    assert!(matches!(report.result, Err(BuildError::Rejected(Rejection::RetainedNotAllowed))));
    assert_eq!(file, source);
}

#[test]
fn a_read_only_project_file_is_left_as_it_is() {
    let folder = folder("inc_readonly", &project(""), MAIN);
    let path = folder.path.join("p.vbp");
    let mut permissions = fs::metadata(&path).unwrap().permissions();
    permissions.set_readonly(true);
    fs::set_permissions(&path, permissions.clone()).unwrap();
    let (report, file) = run(&folder, &folder.input("p.vbp"));
    #[allow(clippy::permissions_set_readonly_false)]
    permissions.set_readonly(false);
    fs::set_permissions(&path, permissions).unwrap();
    assert!(report.result.is_ok());
    assert_eq!(file, project(""));
}

#[test]
fn the_output_named_on_the_command_line_becomes_the_projects() {
    let folder = folder("inc_output", &project(""), MAIN);
    fs::create_dir_all(folder.path.join("bin")).unwrap();
    fs::create_dir_all(folder.path.join("other")).unwrap();
    let mut input = folder.input("p.vbp");
    input.environment.requested_output = Some(folder.path.join("bin\\tool").to_string_lossy().into_owned());
    // The output directory moves this build only.
    input.environment.output_directory = Some(folder.path.join("other"));
    let (report, file) = run(&folder, &input);
    assert_eq!(report.result.unwrap(), folder.path.join("other\\tool.exe"));
    let expected = saved(5).replace(
        "Startup=\"Sub Main\"\r\n",
        "Startup=\"Sub Main\"\r\nExeName32=\"tool.exe\"\r\nPath32=\"bin\"\r\n",
    );
    assert_eq!(file, expected);

    // A name of the project's own, in the project's directory, has no path.
    folder.write("p.vbp", &project("ExeName32=\"own.exe\"\r\n"));
    let (_, file) = run(&folder, &folder.input("p.vbp"));
    let expected = saved(5).replace(
        "Startup=\"Sub Main\"\r\n",
        "Startup=\"Sub Main\"\r\nExeName32=\"own.exe\"\r\n",
    );
    assert_eq!(file, expected);
}

#[test]
fn every_setting_and_part_is_saved_in_its_place() {
    let source = "Type=Exe\r\n\
RelatedDoc=notes.txt\r\n\
Module=Module1; .\\Module1.bas\r\n\
RelatedDoc=sub\\..\\more.txt\r\n\
Reference=*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#.\\my.tlb#Mine\r\n\
DllRestrictions=1\r\n\
IconForm=\"Gone\"\r\n\
Startup=\"(None)\"\r\n\
HelpFile=\"h.chm\"\r\n\
RequireLicenseKey=0\r\n\
NoControlUpgrade=0\r\n\
Title=\"A title\"\r\n\
Command32=\"/x\"\r\n\
Name=\"Prog\"\r\n\
HelpContextID=\"12\"\r\n\
Description=\"About\"\r\n\
CompatibleEXE32=\"old.exe\"\r\n\
MajorVer=2\r\n\
MinorVer=3\r\n\
RevisionVer=4\r\n\
AutoIncrementVer=1\r\n\
ServerSupportFiles=1\r\n\
DllBaseAddress=&H12340000\r\n\
VersionCompanyName=\"Co\"\r\n\
CompilationType=1\r\n\
OptimizationType=7\r\n\
NoAliasing=1\r\n\
StartMode=1\r\n\
Unattended=-1\r\n\
ThreadPerObject=1\r\n\
MaxNumberOfThreads=3\r\n\
RemoveUnusedControlInfo=0\r\n\
DebugStartupOption=1\r\n\
DebugStartupComponent=start\r\n\
UseExistingBrowser=0\r\n\
ProjWinSize=1,2\r\n\
\r\n\
[Extra]\r\n\
Key=a value\r\n";
    let folder = folder("inc_all", source, MAIN);
    let (report, file) = run(&folder, &folder.input("p.vbp"));
    report.result.unwrap();
    // The registered file takes the line's place; its spelling is the registry's.
    let reference = file.lines().nth(1).unwrap().to_string();
    assert!(reference.starts_with("Reference=*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#"));
    assert!(reference.to_ascii_lowercase().ends_with("\\syswow64\\stdole2.tlb#mine"), "{reference}");
    let expected = [
        "Type=Exe",
        &reference,
        "RelatedDoc=notes.txt",
        "Module=Start; Module1.bas",
        "RelatedDoc=more.txt",
        "Startup=\"Sub Main\"",
        "HelpFile=\"h.chm\"",
        "RequireLicenseKey=1",
        "NoControlUpgrade=1",
        "Title=\"A title\"",
        "Command32=\"/x\"",
        "Name=\"Prog\"",
        "HelpContextID=\"12\"",
        "Description=\"About\"",
        "CompatibleMode=\"0\"",
        "CompatibleEXE32=\"old.exe\"",
        "MajorVer=2",
        "MinorVer=3",
        "RevisionVer=5",
        "AutoIncrementVer=1",
        "ServerSupportFiles=1",
        "DllBaseAddress=&H12340000",
        "VersionCompanyName=\"Co\"",
        "CompilationType=-1",
        "OptimizationType=7",
        "FavorPentiumPro(tm)=0",
        "CodeViewDebugInfo=0",
        "NoAliasing=-1",
        "BoundsCheck=0",
        "OverflowCheck=0",
        "FlPointCheck=0",
        "FDIVCheck=0",
        "UnroundedFP=0",
        "StartMode=1",
        "Unattended=-1",
        "Retained=0",
        "ThreadPerObject=-1",
        "MaxNumberOfThreads=3",
        "RemoveUnusedControlInfo=0",
        "DebugStartupOption=1",
        "DebugStartupComponent=Start",
        "UseExistingBrowser=0",
        "",
        "[Extra]",
        "Key=a value",
    ];
    let expected: String = expected.iter().map(|line| format!("{line}\r\n")).collect();
    assert_eq!(file, expected);
}

#[test]
fn a_registered_library_takes_the_place_of_the_lines_file() {
    let line = "Reference=*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#nowhere\\stdole2.tlb#OLE Automation\r\n";
    let folder = folder("inc_registered", &project(line), MAIN);
    let (report, file) = run(&folder, &folder.input("p.vbp"));
    report.result.unwrap();
    let saved = file.lines().nth(1).unwrap().to_ascii_lowercase();
    assert!(saved.starts_with("reference=*\\g{00020430-0000-0000-c000-000000000046}#2.0#0#"), "{saved}");
    assert!(saved.ends_with("windows\\syswow64\\stdole2.tlb#ole automation"), "{saved}");
    assert!(!saved.contains("nowhere"), "{saved}");
}

#[test]
fn debug_startups() {
    let cases = [
        ("", ""),
        ("DebugStartupOption=-1\r\nDebugStartupComponent=x\r\n", ""),
        ("DebugStartupOption=4\r\n", ""),
        ("DebugStartupOption=0\r\n", "DebugStartupOption=0\r\n"),
        ("DebugStartupOption=1\r\nDebugStartupComponent=Gone\r\n", ""),
        ("DebugStartupOption=2\r\n", "DebugStartupOption=2\r\nDebugStartupComponent=(null)\r\n"),
        (
            "DebugStartupOption=3\r\nDebugStartupComponent=\r\n",
            "DebugStartupOption=3\r\nDebugStartupComponent=\r\n",
        ),
    ];
    for (index, (settings, written)) in cases.iter().enumerate() {
        let folder = folder(&format!("inc_debug{index}"), &project(settings), MAIN);
        let (report, file) = run(&folder, &folder.input("p.vbp"));
        report.result.unwrap();
        assert_eq!(file, format!("{}{written}", saved(5)), "{settings}");
    }
}

#[test]
fn the_compatibility_mode_is_saved_as_the_build_read_it() {
    // Without a component, only project compatibility goes on to build. A
    // number that is no mode is no compatibility.
    let cases = [("1", "1"), ("3", "0"), ("-1", "0")];
    for (index, (mode, written)) in cases.iter().enumerate() {
        let settings = format!("CompatibleMode=\"{mode}\"\r\n");
        let folder = folder(&format!("inc_mode{index}"), &project(&settings), MAIN);
        let (report, file) = run(&folder, &folder.input("p.vbp"));
        report.result.unwrap();
        let expected = saved(5).replace("CompatibleMode=\"0\"", &format!("CompatibleMode=\"{written}\""));
        assert_eq!(file, expected, "{mode}");
    }
}

#[test]
fn settings_whose_saved_form_is_not_implemented_refuse_the_build() {
    let gone = "Reference=*\\G{11111111-2222-3333-4444-555555555555}#1.0#0#gone.tlb#Gone\r\n";
    let cases = [
        ("constants", "CondComp=\"a = 1\"\r\n", Unsupported::SavedConstants),
        ("compatible_path", "CompatibleEXE32=\"old.exe.\"\r\n", Unsupported::SavedCompatibility),
        ("name", "Name=\"\"\r\n", Unsupported::SavedName),
        ("reference", gone, Unsupported::SavedReference),
        ("debug", "DebugStartupOption=1\r\n", Unsupported::SavedDebugStartup),
    ];
    for (test, line, part) in cases {
        let folder = folder(&format!("inc_{test}"), &project(line), MAIN);
        let (report, file) = run(&folder, &folder.input("p.vbp"));
        match report.result {
            Err(BuildError::Unsupported { part: found, .. }) => assert_eq!(found, part, "{test}"),
            other => panic!("{test}: {other:?}"),
        }
        assert_eq!(file, project(line), "{test}");
        assert!(!folder.path.join("p.exe").exists(), "{test}");
    }
    let folder = folder("inc_argument", &project(""), MAIN);
    let mut input = folder.input("p.vbp");
    input.conditional_constants = Some("a = 1".into());
    let (report, _) = run(&folder, &input);
    assert!(matches!(
        report.result,
        Err(BuildError::Unsupported { part: Unsupported::SavedConstants, .. })
    ));
}
