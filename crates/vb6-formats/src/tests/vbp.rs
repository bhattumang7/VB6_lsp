use super::*;

/// Parses, for a build, text whose lines break as a project file's do, with CR LF.
fn parse(content: &str) -> VbpFile {
    parse_raw(&content.replace('\n', "\r\n"))
}

/// Parses, for a build, text with its line breaks as written.
fn parse_raw(content: &str) -> VbpFile {
    read(content, VbpReading::Build)
}

fn read(content: &str, reading: VbpReading) -> VbpFile {
    VbpFile::parse_content(Path::new("C:/Projects/Test.vbp"), content, reading).unwrap()
}

#[test]
fn test_parse_simple_vbp() {
    let content = r#"
Type=Exe
Name="TestProject"
Module=ModMain; ModMain.bas
Module=ModUtils; Utils\ModUtils.bas
Class=clsDatabase; clsDatabase.cls
Form=frmMain.frm
Startup="Sub Main"
ExeName32="TestProject.exe"
"#;

    let vbp = parse(content);

    assert_eq!(vbp.project_type, ProjectType::Exe);
    assert_eq!(vbp.name, "TestProject");
    assert_eq!(vbp.modules.len(), 2);
    assert_eq!(vbp.classes.len(), 1);
    assert_eq!(vbp.forms.len(), 1);
    assert_eq!(vbp.startup, Some("Sub Main".to_string()));
    assert_eq!(vbp.exe_name, Some("TestProject.exe".to_string()));
}

#[test]
fn test_project_type_parsing() {
    assert_eq!(ProjectType::from_name("Exe"), Some(ProjectType::Exe));
    assert_eq!(ProjectType::from_name("OleDll"), Some(ProjectType::OleDll));
    assert_eq!(ProjectType::from_name("OLEEXE"), Some(ProjectType::OleExe));
    assert_eq!(ProjectType::from_name("Control"), Some(ProjectType::Control));
    assert_eq!(ProjectType::from_name("Dll"), None);
}

#[test]
fn test_version_info_parsing() {
    let content = r#"
Type=Exe
Name="TestProject"
MajorVer=1
MinorVer=2
RevisionVer=3
AutoIncrementVer=1
VersionCompanyName="Test Company"
VersionFileDescription="Test Description"
VersionLegalCopyright="Copyright 2024"
VersionProductName="Test Product"
"#;

    let vbp = parse(content);

    assert_eq!(vbp.version_info.major, 1);
    assert_eq!(vbp.version_info.minor, 2);
    assert_eq!(vbp.version_info.revision, 3);
    assert!(vbp.version_info.auto_increment);
    assert_eq!(
        vbp.version_info.company_name,
        Some("Test Company".to_string())
    );
    assert_eq!(
        vbp.version_info.file_description,
        Some("Test Description".to_string())
    );
}

#[test]
fn test_compilation_settings_parsing() {
    let content = r#"
Type=Exe
Name="TestProject"
CompilationType=0
OptimizationType=1
FavorPentiumPro(tm)=-1
CodeViewDebugInfo=-1
NoAliasing=-1
BoundsCheck=-1
OverflowCheck=-1
FlPointCheck=-1
FDIVCheck=-1
UnroundedFP=-1
CondComp="DEBUG=1"
"#;

    let vbp = parse(content);

    assert_eq!(
        vbp.compilation.compilation_type,
        CompilationType::NativeCode
    );
    assert_eq!(
        vbp.compilation.optimization_type,
        OptimizationType::FavorSmallCode
    );
    assert!(vbp.compilation.favor_pentium_pro);
    assert!(vbp.compilation.code_view_debug_info);
    assert!(vbp.compilation.no_aliasing);
    assert!(vbp.compilation.bounds_check);
    assert!(vbp.compilation.overflow_check);
    assert!(vbp.compilation.floating_point_check);
    assert!(vbp.compilation.fdiv_check);
    assert!(vbp.compilation.unrounded_fp);
    assert_eq!(
        vbp.compilation.conditional_compile,
        Some("DEBUG=1".to_string())
    );
}

#[test]
fn test_threading_settings_parsing() {
    let content = r#"
Type=OleDll
Name="TestProject"
StartMode=1
Unattended=-1
Retained=-1
ThreadPerObject=0
MaxNumberOfThreads=4
ThreadingModel=1
"#;

    let vbp = parse(content);

    assert_eq!(vbp.threading.start_mode, StartMode::Automation);
    assert!(vbp.threading.unattended);
    assert!(vbp.threading.retained);
    assert!(!vbp.threading.thread_per_object);
    assert_eq!(vbp.threading.max_threads, 4);
    assert_eq!(
        vbp.threading.threading_model,
        ThreadingModel::ApartmentThreaded
    );
}

#[test]
fn test_custom_section_parsing() {
    let content = r#"
Type=Exe
Name="TestProject"

[MS Transaction Server]
AutoRefresh=1
"#;

    let vbp = parse(content);

    let mts_section = vbp.get_custom_section("MS Transaction Server");
    assert!(mts_section.is_some());
    let mts = mts_section.unwrap();
    assert_eq!(mts.entries, [("AutoRefresh".to_string(), "1".to_string())]);
}

#[test]
fn test_compatibility_settings_parsing() {
    let content = r#"
Type=Exe
Name="TestProject"
CompatibleMode="2"
CompatibleEXE32="C:\Projects\MyApp.exe"
NoControlUpgrade=1
RemoveUnusedControlInfo=-1
ServerSupportFiles=-1
"#;

    let vbp = parse(content);

    assert_eq!(vbp.compatibility.mode, CompatibilityMode::Binary);
    assert_eq!(
        vbp.compatibility.compatible_exe,
        Some(PathBuf::from("C:\\Projects\\MyApp.exe"))
    );
    assert!(!vbp.compatibility.upgrade_controls); // NoControlUpgrade=1 means don't upgrade
    assert!(vbp.compatibility.remove_unused_control_info);
    assert!(vbp.compatibility.server_support_files);
}

/// Mode, compatible file and the three settings as written.
fn compatibility(lines: &str) -> (CompatibilityMode, Option<PathBuf>, [Option<String>; 3]) {
    let c = parse(&format!("Type=OleDll\n{lines}")).compatibility;
    (
        c.mode,
        c.compatible_exe,
        [
            c.mode_setting,
            c.compatible_exe_setting,
            c.version_compatible_setting,
        ],
    )
}

fn text(value: &str) -> Option<String> {
    Some(value.to_string())
}

#[test]
fn test_compatible_mode_numbers() {
    use CompatibilityMode::{Binary, NoCompatibility, Project};
    for (written, mode) in [
        ("\"0\"", NoCompatibility),
        ("\"1\"", Project),
        ("\"2\"", Binary),
        ("2", Binary),
        ("\" +1x\"", Project),
        ("\"3\"", NoCompatibility),
        ("\"-1\"", NoCompatibility),
        ("\"Binary\"", NoCompatibility),
        ("", NoCompatibility),
    ] {
        let expected = (mode, None, [text(written.trim_matches('"')), None, None]);
        assert_eq!(
            compatibility(&format!("CompatibleMode={written}")),
            expected,
            "{written}"
        );
    }
}

#[test]
fn test_compatibility_without_a_mode() {
    use CompatibilityMode::{Binary, NoCompatibility};
    let file = Some(PathBuf::from("a.dll"));
    assert_eq!(
        compatibility(""),
        (NoCompatibility, None, [None, None, None])
    );
    assert_eq!(
        compatibility("CompatibleEXE32=\"a.dll\""),
        (NoCompatibility, file.clone(), [None, text("a.dll"), None])
    );
    assert_eq!(
        compatibility("VersionCompatible32=\"1\""),
        (NoCompatibility, None, [None, None, text("1")])
    );
    assert_eq!(
        compatibility("CompatibleEXE32=\"a.dll\"\nVersionCompatible32=\"0\""),
        (
            NoCompatibility,
            file.clone(),
            [None, text("a.dll"), text("0")]
        )
    );
    assert_eq!(
        compatibility("VersionCompatible32=\"1\"\nCompatibleEXE32=\"a.dll\""),
        (Binary, file.clone(), [None, text("a.dll"), text("1")])
    );
    // An empty path still counts as naming one.
    assert_eq!(
        compatibility("CompatibleEXE32=\"\"\nVersionCompatible32=\"1\""),
        (Binary, None, [None, text(""), text("1")])
    );
    // A mode, when present, is what counts.
    assert_eq!(
        compatibility("compatiblemode=\"0\"\ncompatibleexe32=\"a.dll\"\nversioncompatible32=\"1\""),
        (NoCompatibility, file, [text("0"), text("a.dll"), text("1")])
    );
}

#[test]
fn test_get_subproject_references() {
    let content = r#"
Type=Exe
Name="TestProject"
Reference=*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Windows\System32\stdole2.tlb#OLE Automation
Reference=*\ACommonLib.vbp
Reference=*\AUtils.vbp
"#;

    let vbp = parse(content);

    let subprojects = vbp.get_subproject_references();
    assert_eq!(subprojects.len(), 2);

    let compiled = vbp.get_compiled_references();
    assert_eq!(compiled.len(), 1);
}

#[test]
fn optimization_type_values_are_fast_small_none() {
    let optimization = |value: &str| {
        parse(&format!("Type=Exe\nOptimizationType={value}\n"))
            .compilation
            .optimization_type
    };

    assert_eq!(optimization("0"), OptimizationType::FavorFastCode);
    assert_eq!(optimization("1"), OptimizationType::FavorSmallCode);
    assert_eq!(optimization("2"), OptimizationType::None);
}

/// Every setting, each with a value that is not the default one.
const EVERY_SETTING: &str = r#"Type=OleDll
Name="Proj"
Module=modA; modA.bas
Class=clsA; clsA.cls
Form=frmA.frm
UserControl=ctlA.ctl
PropertyPage=pagA.pag
UserDocument=docA.dob
Designer=dsrA.dsr
RelatedDoc=notes.txt
Reference=*\G{00020430-0000-0000-C000-000000000046}#2.0#0#..\stdole2.tlb#OLE Automation
Object={831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0; MSCOMCTL.OCX
Startup="Sub Main"
ExeName32="a.dll"
MajorVer=2
MinorVer=3
RevisionVer=4
AutoIncrementVer=1
VersionCompanyName="co"
VersionFileDescription="fd"
VersionLegalCopyright="lc"
VersionLegalTrademarks="lt"
VersionProductName="pn"
VersionComments="cm"
CompilationType=0
OptimizationType=1
FavorPentiumPro(tm)=-1
CodeViewDebugInfo=-1
NoAliasing=-1
BoundsCheck=-1
OverflowCheck=-1
FlPointCheck=-1
FDIVCheck=-1
UnroundedFP=-1
CondComp="A = 1"
StartMode=1
Unattended=-1
Retained=1
ThreadPerObject=1
MaxNumberOfThreads=5
ThreadingModel=1
CompatibleMode="2"
VersionCompatible32="1"
CompatibleEXE32="old.dll"
NoControlUpgrade=1
RemoveUnusedControlInfo=1
ServerSupportFiles=-1
Title="t"
"#;

#[test]
fn every_setting_is_known_in_any_case() {
    let parse = |content: &str| {
        let vbp = parse(content);
        let mut others: Vec<_> = vbp.properties.clone().into_iter().collect();
        others.sort();
        let ordered = VbpFile { properties: Default::default(), ..vbp };
        (format!("{ordered:?}"), others)
    };
    let recased = |change: fn(&str) -> String| -> String {
        EVERY_SETTING
            .lines()
            .map(|line| {
                let (key, value) = line.split_once('=').unwrap();
                format!("{}={value}\n", change(key))
            })
            .collect()
    };

    let written = parse(EVERY_SETTING);
    assert_eq!(written.1, [("Title".to_string(), "t".to_string())]);
    assert_eq!(parse(&recased(str::to_ascii_uppercase)), written);
    assert_eq!(parse(&recased(str::to_ascii_lowercase)), written);
}

use VbpLoadErrorKind::{BadFormat, InvalidValue, UnknownSetting};

fn sections(vbp: &VbpFile) -> Vec<(&str, Vec<(&str, &str)>)> {
    vbp.custom_sections
        .iter()
        .map(|s| {
            let entries = s.entries.iter().map(|(k, v)| (k.as_str(), v.as_str())).collect();
            (s.name.as_str(), entries)
        })
        .collect()
}

fn errors(vbp: &VbpFile) -> Vec<(usize, VbpLoadErrorKind)> {
    vbp.errors.iter().map(|e| (e.line, e.kind.clone())).collect()
}

fn unknown(name: &str) -> VbpLoadErrorKind {
    UnknownSetting(name.to_string())
}

fn properties(vbp: &VbpFile) -> Vec<(&str, &str)> {
    let mut all: Vec<_> =
        vbp.properties.iter().map(|(k, v)| (k.as_str(), v.as_str())).collect();
    all.sort_unstable();
    all
}

/// Name, path and line of each member.
fn members(list: &[ProjectMember]) -> Vec<(&str, &str, usize)> {
    list.iter()
        .map(|m| (m.name.as_str(), m.relative_path.to_str().unwrap(), m.line))
        .collect()
}

#[test]
fn a_name_that_is_no_setting_is_an_error_and_the_rest_is_read() {
    let vbp = parse("SomeThing=1\niconform=2\n Odd Name \t=x\n=y\nTitle=t\n");

    assert_eq!(
        errors(&vbp),
        [(1, unknown("SomeThing")), (3, unknown("Odd Name")), (4, unknown(""))]
    );
    assert_eq!(properties(&vbp), [("IconForm", "2"), ("Title", "t")]);
    assert_eq!(vbp.errors[0].number(), 0x800a_c392);
    assert_eq!(vbp.errors[0].to_string(), "project file line 1: unknown setting 'SomeThing'");
}

#[test]
fn one_quote_comes_off_each_end_and_blanks_stay() {
    for (written, value) in [
        ("plain", "plain"),
        ("\"quoted\"", "quoted"),
        ("\"\"twice\"\"", "\"twice\""),
        ("\"open", "open"),
        ("close\"", "close"),
        ("  spaced  ", "  spaced  "),
        (" \"after a blank\"", " \"after a blank"),
        ("\"blank after\" ", "blank after\" "),
        ("\"", ""),
        ("\"\"", ""),
        ("", ""),
        ("a=b", "a=b"),
    ] {
        let vbp = parse(&format!("Title={written}\nPath32=p\n"));
        assert_eq!(properties(&vbp), [("Path32", "p"), ("Title", value)], "{written:?}");
        assert_eq!(errors(&vbp), [], "{written:?}");
    }
}

#[test]
fn the_last_of_a_repeated_setting_counts() {
    let vbp = parse("MajorVer=1\nTitle=a\nMajorVer=7\nTitle=b\n");

    assert_eq!(vbp.version_info.major, 7);
    assert_eq!(properties(&vbp), [("Title", "b")]);
}

#[test]
fn blanks_lead_a_line_and_trail_a_name() {
    let vbp = parse("\n \t Title \t =x\n");

    assert_eq!(properties(&vbp), [("Title", "x")]);
    assert_eq!(errors(&vbp), []);
}

#[test]
fn a_line_without_an_equals_sign_before_the_first_setting_names_nothing() {
    let vbp = parse("junk\nmore junk\nTitle=x\n");

    assert_eq!(properties(&vbp), [("Title", "x")]);
    assert_eq!(errors(&vbp), []);
}

#[test]
fn a_line_without_an_equals_sign_later_joins_the_next_name() {
    let vbp = parse("Title=x\njunk\nPath32=p\nName=n");

    assert_eq!(errors(&vbp), [(2, unknown("junk\r\nPath32"))]);
    assert_eq!(properties(&vbp), [("Title", "x")]);
    assert_eq!(vbp.name, "n");

    // At the end there is nothing to join.
    let vbp = parse("Title=x\njunk\n");
    assert_eq!(errors(&vbp), []);
}

#[test]
fn a_form_file_is_not_a_project() {
    let vbp = parse("VERSION 5.00\nBegin VB.Form F\n");

    assert_eq!(errors(&vbp), [(1, unknown("VERSION 5.00"))]);
}

#[test]
fn a_member_path_ends_at_the_break_and_keeps_its_quote() {
    let vbp = parse("Module=\"a; \t b.bas\"\nForm= f ;x.frm \nClass=c;d;e\n");

    assert_eq!(members(&vbp.modules), [("a", "b.bas\"", 1)]);
    assert_eq!(members(&vbp.forms), [("", " f ;x.frm ", 2)]);
    assert_eq!(members(&vbp.classes), [("c", "d;e.cls", 3)]);
    assert_eq!(vbp.skipped_lines, Vec::<usize>::new());
}

#[test]
fn an_entry_without_a_path_stands_for_its_own_text() {
    let vbp = parse(
        "module=m\nClass=c;\nUserControl=\nObject={g}#1.0#0\nRelatedDoc=\nVBX=a.vbx\nTitle=t\n",
    );

    assert_eq!(members(&vbp.modules), [("m", "module=.bas", 1)]);
    assert_eq!(members(&vbp.classes), [("c", "Class=.cls", 2)]);
    assert_eq!(members(&vbp.user_controls), [("", "UserControl=.ctl", 3)]);
    assert_eq!(vbp.objects.len(), 1);
    assert_eq!(
        (vbp.objects[0].guid.as_str(), vbp.objects[0].filename.as_str()),
        ("g", "")
    );
    assert_eq!(vbp.related_documents, [Path::new("C:/Projects").join("RelatedDoc=")]);
    assert_eq!(properties(&vbp), [("Title", "t")]);
    assert_eq!(errors(&vbp), []);
}

#[test]
fn after_a_member_a_single_character_break_passes_over_the_next_line() {
    for separator in ["\n", "\r"] {
        let content = [
            "Module=a; a.bas",
            "Module=b; b.bas",
            "Form=c.frm",
            "Title=passed over",
            "Path32=p",
            "Reference=*\\Ax.vbp",
            "Command32=q",
            "Object={g}#1.0#0; o.ocx",
            "Name=lost",
            "",
        ]
        .join(separator);
        let vbp = parse_raw(&content);

        assert_eq!(members(&vbp.modules), [("a", "a.bas", 1)], "{separator:?}");
        assert_eq!(members(&vbp.forms), [("", "c.frm", 3)]);
        assert_eq!(vbp.skipped_lines, [2, 4, 9]);
        // Other settings pass over nothing.
        assert_eq!(properties(&vbp), [("Command32", "q"), ("Path32", "p")]);
        assert_eq!(vbp.references.len(), 1);
        assert_eq!(vbp.objects[0].filename, "o.ocx");
        assert_eq!(vbp.name, "Test");
        assert_eq!(errors(&vbp), []);
    }
}

#[test]
fn a_blank_line_after_a_member_is_no_loss() {
    let vbp = parse_raw("Module=a; a.bas\n\nModule=b; b.bas");

    assert_eq!(members(&vbp.modules), [("a", "a.bas", 1), ("b", "b.bas", 3)]);
    assert_eq!(vbp.skipped_lines, Vec::<usize>::new());
}

#[test]
fn a_member_path_has_a_longest_length() {
    let longest = format!("{}.bas", "a".repeat(255));
    let vbp = parse(&format!("Module=m; {longest}\nModule=n; b{longest}\nTitle=t\n"));

    assert_eq!(members(&vbp.modules), [("m", longest.as_str(), 1)]);
    assert_eq!(errors(&vbp), [(2, BadFormat)]);
    assert_eq!(vbp.errors[0].number(), 0x800a_c38b);
    assert_eq!(properties(&vbp), [("Title", "t")]);
}

#[test]
fn section_lines_are_taken_as_written() {
    let vbp = parse("Title=x\n\n[A]\n k = \"v\" \n\nj=\n[B]Name=n\n[A]\nlast=1");

    assert_eq!(
        sections(&vbp),
        [
            ("A", vec![("k ", " \"v\" "), ("j", "")]),
            ("B", vec![("Name", "n")]),
            ("A", vec![("last", "1")]),
        ]
    );
    assert_eq!(vbp.get_custom_section("a").map(|s| s.entries.len()), Some(2));
    assert_eq!(vbp.name, "Test");
    assert_eq!(errors(&vbp), []);
}

#[test]
fn a_section_must_be_well_formed() {
    for (content, line) in [
        ("Title=x\n[A\nk=v\n", 2),
        ("Title=x\n[A]\nk=v\njunk\n", 4),
        // A key runs to the next `=`, so these hold a line break.
        ("Title=x\n[A]\njunk\nk=v\n", 3),
        ("Title=x\n[A]\nk\r=v\n", 3),
        ("Title=x\n[A]\n=v\n", 3),
        ("Title=x\n[A]\nk[=v\n", 3),
        ("Title=x\n[A]\nk]=v\n", 3),
        // A key stands once in its section, whatever its case.
        ("Title=x\n[A]\nk=1\nj=2\nK=3\n", 5),
    ] {
        assert_eq!(errors(&parse(content)), [(line, BadFormat)], "{content:?}");
    }
}

#[test]
fn a_section_name_is_not_empty_and_has_no_opening_bracket() {
    for content in ["Title=x\n[]\nk=v\n", "Title=x\n[a[b]\nk=v\n"] {
        let vbp = parse(content);
        assert_eq!(errors(&vbp), [(2, VbpLoadErrorKind::SectionName)], "{content:?}");
        assert_eq!(vbp.errors[0].number(), 0x8007_000e);
        assert_eq!(sections(&vbp), []);
    }
}

#[test]
fn a_long_name_or_key_keeps_its_first_bytes() {
    let long = "n".repeat(300);
    let kept = "n".repeat(255);
    // A long key never matches what was kept of an earlier one; a key as long as
    // what was kept does.
    let vbp = parse(&format!("Title=x\n[{long}]\n{long}=1\n{long}=2\n"));
    assert_eq!(sections(&vbp), [(kept.as_str(), vec![(kept.as_str(), "1"), (kept.as_str(), "2")])]);
    assert_eq!(errors(&vbp), []);

    let vbp = parse(&format!("Title=x\n[A]\n{long}=1\n{kept}=2\n"));
    assert_eq!(errors(&vbp), [(4, BadFormat)]);
}

#[test]
fn a_long_key_is_not_divided_inside_a_character() {
    let key = format!("{}\u{3042}b", "k".repeat(254));
    let content = format!("Title=x\n[A]\n{key}=1\n");
    let vbp = VbpFile::parse_content_in(
        Path::new("Test.vbp"),
        &content,
        VbpReading::Build,
        encoding_rs::SHIFT_JIS,
    )
    .unwrap();

    assert_eq!(sections(&vbp), [("A", vec![(&key[..254], "1")])]);
}

#[test]
fn the_entries_before_the_sections_keep_their_order() {
    let vbp = parse(
        "Type=Exe\r\nModule=m; m.bas\r\nReference=*\\Ax.vbp\r\nRelatedDoc=r.txt\r\nTitle=\"t\"\r\n[A]\r\nk=v\r\n",
    );
    let entries: Vec<_> = vbp.entries.iter().map(|(k, v)| (k.as_str(), v.as_str())).collect();

    assert_eq!(
        entries,
        [
            ("Type", "Exe"),
            ("Module", "m.bas"),
            ("Reference", "*\\Ax.vbp"),
            ("RelatedDoc", "r.txt"),
            ("Title", "t"),
        ]
    );
}

#[test]
fn a_heading_before_any_setting_starts_no_section() {
    let vbp = parse("[A]\nTitle=x\n");

    assert!(vbp.custom_sections.is_empty());
    assert_eq!(properties(&vbp), [("Title", "x")]);
}

#[test]
fn a_switch_is_on_for_a_number_other_than_zero() {
    for (written, on) in [
        ("-1", true),
        ("1", true),
        (" 2x", true),
        ("0", false),
        ("True", false),
        ("", false),
    ] {
        let vbp = parse(&format!(
            "BoundsCheck={written}\nAutoIncrementVer={written}\nThreadPerObject={written}\n"
        ));
        assert_eq!(
            (
                vbp.compilation.bounds_check,
                vbp.version_info.auto_increment,
                vbp.threading.thread_per_object
            ),
            (on, on, on),
            "{written:?}"
        );
    }
}

#[test]
fn writing_the_upgrade_setting_turns_the_upgrade_off() {
    assert!(parse("Type=Exe\n").compatibility.upgrade_controls);
    for written in ["0", "1", ""] {
        let vbp = parse(&format!("NoControlUpgrade={written}\n"));
        assert!(!vbp.compatibility.upgrade_controls, "{written:?}");
    }
}

#[test]
fn a_dll_is_retained_only_when_unattended() {
    assert!(!parse("Retained=1\n").threading.retained);
    assert!(parse("Retained=1\nUnattended=1\n").threading.retained);
}

#[test]
fn startup_none_is_no_startup_object() {
    assert_eq!(parse("Startup=\"(NONE)\"\n").startup, None);
    assert_eq!(parse("Startup=\"\"\n").startup, None);
    assert_eq!(parse("ExeName=\"a.exe\"\n").exe_name, None);
}

#[test]
fn values_a_setting_cannot_have() {
    let vbp = parse(
        "Type=Dll\nMajorVer=10000\nMinorVer=-1\nRevisionVer=9999\nStartMode=2\n\
         Unattended=1\nMaxNumberOfThreads=0\nThreadingModel=1\nDllBaseAddress=&H1234\n",
    );

    assert_eq!(
        errors(&vbp),
        [
            (1, InvalidValue("Type")),
            (2, InvalidValue("MajorVer")),
            (3, InvalidValue("MinorVer")),
            (5, InvalidValue("StartMode")),
            (7, InvalidValue("MaxNumberOfThreads")),
            (8, InvalidValue("ThreadingModel")),
            (9, InvalidValue("DllBaseAddress")),
        ]
    );
    assert_eq!(
        (vbp.version_info.major, vbp.version_info.minor, vbp.version_info.revision),
        (1, 0, 9999)
    );
    assert_eq!(vbp.project_type, ProjectType::Exe);
    assert_eq!(vbp.threading.max_threads, 1);
    assert_eq!(vbp.threading.threading_model, ThreadingModel::SingleThreaded);
    assert_eq!(vbp.errors[0].number(), 0x800a_c38e);
}

#[test]
fn values_at_the_limits_are_accepted() {
    let vbp = parse(
        "Type=Control\nMaxNumberOfThreads=32767\nUnattended=1\nThreadingModel=1\n\
         DllBaseAddress=&H11000000\n",
    );

    assert_eq!(errors(&vbp), []);
    assert_eq!(vbp.threading.max_threads, 32767);
    assert_eq!(vbp.threading.threading_model, ThreadingModel::ApartmentThreaded);
    // A count of zero matters only to an unattended project with a shared pool.
    assert_eq!(errors(&parse("MaxNumberOfThreads=0\n")), []);
    assert_eq!(errors(&parse("Unattended=1\nThreadPerObject=1\nMaxNumberOfThreads=0\n")), []);
}

#[test]
fn base_addresses() {
    for (written, address) in [
        ("&H11000000", Some(0x1100_0000)),
        (" &h10000 ", Some(0x1_0000)),
        ("&O200000", Some(0x1_0000)),
        ("65536", Some(65536)),
        ("&H11000000&", Some(0x1100_0000)),
        ("&H1000", None),
        ("0", None),
        ("-65536", None),
        ("&H80000000", None),
        ("x", None),
        ("", None),
    ] {
        assert_eq!(dll_base_address(written), address, "{written:?}");
    }
}

/// An editor reads every line by itself, whatever breaks the lines.
#[test]
fn an_editor_reads_every_line() {
    for separator in ["\n", "\r", "\r\n"] {
        let content = [
            "Module=a; a.bas",
            "Module=b; b.bas",
            "Form=c.frm",
            "Title=t",
            "junk",
            "Path32=p",
            "Reference=*\\Ax.vbp",
            "Command32=q",
            "Object={g}#1.0#0; o.ocx",
            "Name=App",
            "",
        ]
        .join(separator);
        let vbp = read(&content, VbpReading::Editor);

        assert_eq!(members(&vbp.modules), [("a", "a.bas", 1), ("b", "b.bas", 2)], "{separator:?}");
        assert_eq!(members(&vbp.forms), [("", "c.frm", 3)]);
        assert_eq!(properties(&vbp), [("Command32", "q"), ("Path32", "p"), ("Title", "t")]);
        assert!(matches!(&vbp.references[..], [TypeLibReference::Subproject { line: 7, .. }]));
        assert_eq!(vbp.objects.len(), 1);
        assert_eq!((vbp.objects[0].filename.as_str(), vbp.objects[0].line), ("o.ocx", 9));
        assert_eq!(vbp.name, "App");
        assert_eq!(vbp.skipped_lines, [0usize; 0]);
        assert_eq!(errors(&vbp), []);
    }
}

#[test]
fn an_editor_drops_the_blanks_and_quotes_a_build_keeps() {
    let content = " Type = OleDll \r\nName=\"App\" \r\nTitle=\"\"t\"\"\r\n\
        Module= m ;  x.bas \r\nForm=\"f.frm\"\r\nStartup= Sub Main \r\n";

    let editor = read(content, VbpReading::Editor);

    assert_eq!(editor.project_type, ProjectType::OleDll);
    assert_eq!(editor.name, "App");
    assert_eq!(properties(&editor), [("Title", "t")]);
    assert_eq!(members(&editor.modules), [("m", "x.bas", 4)]);
    assert_eq!(members(&editor.forms), [("", "\"f.frm\"", 5)]);
    assert_eq!(editor.startup.as_deref(), Some("Sub Main"));
    assert_eq!(errors(&editor), []);

    let build = parse_raw(content);
    assert_eq!(build.project_type, ProjectType::Exe);
    assert_eq!(build.name, "App\" ");
    assert_eq!(properties(&build), [("Title", "\"t\"")]);
    assert_eq!(members(&build.modules), [(" m ", "x.bas ", 4)]);
    assert_eq!(members(&build.forms), [("", "f.frm\"", 5)]);
    assert_eq!(build.startup.as_deref(), Some(" Sub Main "));
    assert_eq!(errors(&build), [(1, InvalidValue("Type"))]);
}

#[test]
fn an_editor_refuses_nothing() {
    let long = "a".repeat(300);
    let content = format!(
        "VERSION 5.00\nSomeThing= 1 \nType=Nothing\nMajorVer=20000\nModule={long}.bas\n[open\n"
    );

    let vbp = read(&content, VbpReading::Editor);

    assert_eq!(errors(&vbp), []);
    assert_eq!(vbp.project_type, ProjectType::Exe);
    assert_eq!(vbp.version_info.major, 1);
    assert_eq!(properties(&vbp), [("SomeThing", "1")]);
    assert_eq!(members(&vbp.modules), [("", format!("{long}.bas").as_str(), 5)]);
    assert!(vbp.custom_sections.is_empty());
}

#[test]
fn an_editor_reads_the_other_entries() {
    let content = "[First]\n a = 1 \njunk\n[Second]\nb=\"2\"\n";
    let vbp = read(content, VbpReading::Editor);
    assert_eq!(sections(&vbp), [("First", vec![("a", "1")]), ("Second", vec![("b", "\"2\"")])]);

    let vbp = read(
        "Module=\nRelatedDoc= a;b.txt \nObject={g}#2.0#0#o.ocx\nObject={h}#1.0\n\
         VBX=v.vbx\nExeName=\"a.exe\"\n",
        VbpReading::Editor,
    );
    assert_eq!(members(&vbp.modules), [("", "", 1)]);
    assert_eq!(vbp.related_documents, [Path::new("C:/Projects").join("a;b.txt")]);
    assert_eq!(vbp.objects.len(), 1);
    assert_eq!(
        (vbp.objects[0].guid.as_str(), vbp.objects[0].version.as_str()),
        ("g", "2.0")
    );
    assert_eq!((vbp.objects[0].filename.as_str(), vbp.objects[0].line), ("o.ocx", 3));
    assert_eq!(properties(&vbp), [("VBX", "v.vbx")]);
    assert_eq!(vbp.exe_name.as_deref(), Some("a.exe"));
}
