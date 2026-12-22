use super::*;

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

    let vbp = VbpFile::parse_content(Path::new("C:\\Projects\\Test.vbp"), content).unwrap();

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
    assert_eq!(ProjectType::from_str("Exe"), ProjectType::Exe);
    assert_eq!(ProjectType::from_str("OleDll"), ProjectType::OleDll);
    assert_eq!(ProjectType::from_str("OLEEXE"), ProjectType::OleExe);
    assert_eq!(ProjectType::from_str("Control"), ProjectType::Control);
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

    let vbp = VbpFile::parse_content(Path::new("C:\\Projects\\Test.vbp"), content).unwrap();

    assert_eq!(vbp.version_info.major, 1);
    assert_eq!(vbp.version_info.minor, 2);
    assert_eq!(vbp.version_info.revision, 3);
    assert_eq!(vbp.version_info.auto_increment, 1);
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

    let vbp = VbpFile::parse_content(Path::new("C:\\Projects\\Test.vbp"), content).unwrap();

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
Type=Exe
Name="TestProject"
StartMode=1
Unattended=-1
Retained=-1
ThreadPerObject=0
MaxNumberOfThreads=4
ThreadingModel=1
"#;

    let vbp = VbpFile::parse_content(Path::new("C:\\Projects\\Test.vbp"), content).unwrap();

    assert_eq!(vbp.threading.start_mode, StartMode::Automation);
    assert!(vbp.threading.unattended);
    assert!(vbp.threading.retained);
    assert_eq!(vbp.threading.thread_per_object, Some(0));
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

    let vbp = VbpFile::parse_content(Path::new("C:\\Projects\\Test.vbp"), content).unwrap();

    let mts_section = vbp.get_custom_section("MS Transaction Server");
    assert!(mts_section.is_some());
    let mts = mts_section.unwrap();
    assert_eq!(mts.get("AutoRefresh"), Some(&"1".to_string()));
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

    let vbp = VbpFile::parse_content(Path::new("C:\\Projects\\Test.vbp"), content).unwrap();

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
    let content = format!("Type=OleDll\n{lines}");
    let c = VbpFile::parse_content(Path::new("C:\\Projects\\Test.vbp"), &content)
        .unwrap()
        .compatibility;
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

    let vbp = VbpFile::parse_content(Path::new("C:\\Projects\\Test.vbp"), content).unwrap();

    let subprojects = vbp.get_subproject_references();
    assert_eq!(subprojects.len(), 2);

    let compiled = vbp.get_compiled_references();
    assert_eq!(compiled.len(), 1);
}

#[test]
fn optimization_type_values_are_fast_small_none() {
    let optimization = |value: &str| {
        let content = format!("Type=Exe\nOptimizationType={value}\n");
        VbpFile::parse_content(Path::new("C:/Projects/Test.vbp"), &content)
            .unwrap()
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
        let vbp = VbpFile::parse_content(Path::new("C:/Projects/Test.vbp"), content).unwrap();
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
    assert_eq!(written.1, [("Title".to_string(), "\"t\"".to_string())]);
    assert_eq!(parse(&recased(str::to_ascii_uppercase)), written);
    assert_eq!(parse(&recased(str::to_ascii_lowercase)), written);
}

#[test]
fn a_name_that_is_no_setting_keeps_its_spelling() {
    let vbp = VbpFile::parse_content(Path::new("C:/Projects/Test.vbp"), "SomeThing=1\niconform=2\n")
        .unwrap();
    let mut others: Vec<_> = vbp.properties.into_iter().collect();
    others.sort();

    assert_eq!(
        others,
        [("IconForm".to_string(), "2".to_string()), ("SomeThing".to_string(), "1".to_string())]
    );
}
