use vb6_formats::vbp::ProjectType;
use vb6_make::project_file::ProjectText;
use vb6_make::settings::*;

fn read(kind: ProjectType, text: &str, edition: Edition) -> ProjectSettings {
    ProjectSettings::read(kind, &ProjectText::parse(text).unwrap(), edition)
}

fn defaults() -> ProjectSettings {
    ProjectSettings {
        native_code: true,
        optimization: Optimization::Speed,
        switches: NativeSwitches::default(),
        unattended: false,
        retained: false,
        require_license_key: false,
        thread_per_object: false,
        max_threads: 1,
        apartment_threaded: false,
        dll_base_address: 0x1100_0000,
        server_support_files: false,
        startup: Startup::SubMain,
        version: VersionNumbers { major: 1, minor: 0, revision: 0, auto_increment: false },
        version_strings: Default::default(),
        title: String::new(),
        exe_name: String::new(),
        path: String::new(),
        resource_file: None,
        c2_switches: None,
        link_switches: None,
    }
}

#[test]
fn an_empty_project_has_the_defaults() {
    assert_eq!(read(ProjectType::Exe, "", Edition::Professional), defaults());
    assert_eq!(
        read(ProjectType::Exe, "", Edition::Learning),
        ProjectSettings { native_code: false, ..defaults() }
    );
}

#[test]
fn every_setting_is_read() {
    let text = "CompilationType=-1\nOptimizationType=1\nFavorPentiumPro(tm)=-1\nCodeViewDebugInfo=-1\n\
NoAliasing=-1\nBoundsCheck=-1\nOverflowCheck=-1\nFlPointCheck=-1\nFDIVCheck=-1\nUnroundedFP=-1\n\
Unattended=-1\nRetained=1\nRequireLicenseKey=1\nThreadPerObject=-1\nMaxNumberOfThreads=4\nThreadingModel=1\n\
DllBaseAddress=&H12340000\nServerSupportFiles=1\nStartup=\"(None)\"\nMajorVer=2\nMinorVer=3\n\
RevisionVer=4\nAutoIncrementVer=1\nVersionComments=\"c\"\nVersionCompanyName=\"n\"\n\
VersionFileDescription=\"d\"\nVersionLegalCopyright=\"r\"\nVersionLegalTrademarks=\"t\"\n\
VersionProductName=\"p\"\nTitle=\"T\"\nExeName32=\"a.dll\"\nPath32=\"bin\"\nResFile32=\"r.res\"\n\
[VBCompiler]\nC2Switches=/x\nLinkSwitches=/y\n";
    assert_eq!(
        read(ProjectType::OleDll, text, Edition::Professional),
        ProjectSettings {
            native_code: false,
            optimization: Optimization::Size,
            switches: NativeSwitches {
                favor_pentium_pro: true,
                code_view_debug_info: true,
                no_aliasing: true,
                bounds_check: true,
                overflow_check: true,
                floating_point_check: true,
                fdiv_check: true,
                unrounded_fp: true,
            },
            unattended: true,
            retained: true,
            require_license_key: true,
            thread_per_object: true,
            max_threads: 4,
            apartment_threaded: true,
            dll_base_address: 0x1234_0000,
            server_support_files: true,
            startup: Startup::Nothing,
            version: VersionNumbers { major: 2, minor: 3, revision: 4, auto_increment: true },
            version_strings: ["c", "n", "d", "r", "t", "p"].map(String::from),
            title: "T".into(),
            exe_name: "a.dll".into(),
            path: "bin".into(),
            resource_file: Some("r.res".into()),
            c2_switches: Some("/x".into()),
            link_switches: Some("/y".into()),
        }
    );
}

#[test]
fn compilation_and_optimisation_values() {
    let pro = Edition::Professional;
    assert!(read(ProjectType::Exe, "CompilationType=0", Edition::Learning).native_code);
    assert!(!read(ProjectType::Exe, "CompilationType=1", pro).native_code);
    assert_eq!(read(ProjectType::Exe, "OptimizationType=0", pro).optimization, Optimization::Speed);
    assert_eq!(read(ProjectType::Exe, "OptimizationType=2", pro).optimization, Optimization::Off);
    assert_eq!(read(ProjectType::Exe, "OptimizationType=7", pro).optimization, Optimization::Size);
}

#[test]
fn version_numbers_out_of_range_are_replaced() {
    let version = |text: &str| read(ProjectType::Exe, text, Edition::Professional).version;
    let numbers = |major, minor, revision| VersionNumbers { major, minor, revision, auto_increment: false };
    assert_eq!(version("MajorVer=10000\nMinorVer=10000\nRevisionVer=-1"), numbers(1, 0, 0));
    assert_eq!(version("MajorVer=-2\nMinorVer=9999\nRevisionVer=9999"), numbers(1, 9999, 9999));
    assert_eq!(version("MajorVer=0\nMinorVer= +7x\nRevisionVer=abc"), numbers(0, 7, 0));
}

#[test]
fn revision_advances_only_when_asked_and_below_the_limit() {
    let after = |revision, auto_increment| {
        VersionNumbers { major: 1, minor: 0, revision, auto_increment }.revision_after_build()
    };
    assert_eq!((after(5, true), after(5, false), after(9999, true)), (6, 5, 9999));
}

#[test]
fn threading_model_depends_on_the_project() {
    let apartment = |kind, text: &str| read(kind, text, Edition::Professional).apartment_threaded;
    assert!(apartment(ProjectType::Control, "ThreadingModel=1"));
    assert!(!apartment(ProjectType::OleExe, "ThreadingModel=1"));
    assert!(!apartment(ProjectType::OleDll, "ThreadingModel=0\nUnattended=1"));
    assert!(!apartment(ProjectType::OleDll, "ThreadingModel=2"));
    assert!(apartment(ProjectType::OleDll, "Unattended=1"));
    assert!(apartment(ProjectType::OleDll, "Unattended=1\nThreadingModel=255"));
    assert!(!apartment(ProjectType::OleDll, ""));
    assert!(!apartment(ProjectType::OleExe, "Unattended=1"));
}

#[test]
fn retention_needs_unattended_and_thread_counts_are_corrected() {
    let settings = |text: &str| read(ProjectType::OleDll, text, Edition::Professional);
    assert!(!settings("Retained=1").retained);
    assert!(settings("RequireLicenseKey=0").require_license_key);
    assert!(!settings("").require_license_key);
    assert!(settings("RequireLicenseKey=-1").require_license_key);
    assert_eq!(settings("Unattended=1\nMaxNumberOfThreads=0").max_threads, 1);
    assert_eq!(settings("Unattended=1\nMaxNumberOfThreads=32768").max_threads, 1);
    assert_eq!(settings("Unattended=1\nMaxNumberOfThreads=32767").max_threads, 32767);
    assert_eq!(settings("Unattended=1\nThreadPerObject=1\nMaxNumberOfThreads=0").max_threads, 0);
    assert_eq!(settings("MaxNumberOfThreads=0").max_threads, 0);
}

#[test]
fn startup_values_by_project_type() {
    let startup = |kind, value: &str| read(kind, &format!("Startup={value}"), Edition::Professional).startup;
    assert_eq!(startup(ProjectType::Exe, "\"Form1\""), Startup::Form("Form1".into()));
    assert_eq!(startup(ProjectType::Exe, "\"sub main\""), Startup::SubMain);
    assert_eq!(startup(ProjectType::Exe, "\"(None)\""), Startup::Form("(None)".into()));
    assert_eq!(startup(ProjectType::OleExe, "\"(none)\""), Startup::Nothing);
    assert_eq!(startup(ProjectType::OleDll, "\"Form1\""), Startup::SubMain);
}

#[test]
fn base_addresses() {
    let base = |value: &str| {
        read(ProjectType::OleDll, &format!("DllBaseAddress={value}"), Edition::Professional).dll_base_address
    };
    assert_eq!(base("&H400000"), 0x40_0000);
    assert_eq!(base(" &h400000& "), 0x40_0000);
    assert_eq!(base("&O200000"), 0x1_0000);
    assert_eq!(base("4194304"), 0x40_0000);
    assert_eq!(base("&H7FFF0000"), 0x7fff_0000);
    for rejected in [
        "", "&", "&X1", "&H400001", "&H8000", "0", "&H80000000", "-4194304", "4194304.0",
        "&H40 0000", "&H400000&&", "&HFFFFFFFF0000", "&O9", "4A0000", "x",
    ] {
        assert_eq!(base(rejected), 0x1100_0000, "{rejected}");
    }
}

#[test]
fn title_is_read_whole_and_empty_resource_file_is_none() {
    let long = "é".repeat(50);
    let settings = read(ProjectType::Exe, &format!("Title={long}\nResFile32=\"\""), Edition::Professional);
    assert_eq!(settings.title, long);
    assert_eq!(settings.resource_file, None);
}

#[test]
fn a_title_is_cut_to_thirty_nine_bytes_of_the_code_page() {
    let single = encoding_rs::WINDOWS_1252;
    assert_eq!(truncated(&"é".repeat(50), single), "é".repeat(39));
    assert_eq!(truncated("short", single), "short");
    let double = encoding_rs::SHIFT_JIS;
    // Nineteen characters of two bytes make 38; a twentieth does not fit.
    assert_eq!(truncated(&"日".repeat(25), double), "日".repeat(19));
    // A single byte still fits after them, and nothing follows the character
    // that did not.
    assert_eq!(truncated(&format!("{}a", "日".repeat(19)), double), format!("{}a", "日".repeat(19)));
    assert_eq!(truncated(&format!("a{}", "日".repeat(19)), double), format!("a{}", "日".repeat(19)));
    assert_eq!(truncated(&format!("ab{}c", "日".repeat(19)), double), format!("ab{}", "日".repeat(18)));
}

#[test]
fn project_types() {
    let kinds = [ProjectType::Exe, ProjectType::OleExe, ProjectType::OleDll, ProjectType::Control];
    assert_eq!(kinds.map(extension), ["exe", "exe", "dll", "ocx"]);
    assert_eq!(kinds.map(is_in_process), [false, false, true, true]);
}

#[test]
fn dll_restrictions_changes_no_setting() {
    let without = read(ProjectType::OleDll, "Type=OleDll\n", Edition::Enterprise);
    let with = read(ProjectType::OleDll, "Type=OleDll\nDllRestrictions=1\n", Edition::Enterprise);

    assert_eq!(with, without);
}
