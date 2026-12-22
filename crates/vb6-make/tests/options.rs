use std::path::{Path, PathBuf};

use vb6_formats::vbp::{ProjectType, VbpFile, VbpReading};
use vb6_make::options::*;
use vb6_make::project_file::ProjectText;
use vb6_make::settings::{Edition, ProjectSettings, Startup};

const PROJECT: &str = r"C:\work\app\Thing.vbp";

fn environment() -> BuildEnvironment {
    BuildEnvironment {
        edition: Edition::Professional,
        product_directory: PathBuf::from(r"C:\VB98"),
        requested_output: None,
        output_directory: None,
    }
}

fn facts() -> SourceFacts {
    SourceFacts {
        has_sub_main: true,
        startup_form_exists: false,
        has_creatable_component: true,
        has_public_object: false,
        has_visual_designer: false,
    }
}

fn build_in(
    text: &str,
    facts: SourceFacts,
    environment: &BuildEnvironment,
    project_path: &Path,
) -> Result<BuildOptions, Rejection> {
    let text = &text.replace('\n', "\r\n");
    let project = VbpFile::parse_content(project_path, text, VbpReading::Build).unwrap();
    let settings = ProjectSettings::read(
        project.project_type,
        &ProjectText::parse(text).unwrap(),
        environment.edition,
    );
    build_options(&project, project_path, &settings, &facts, environment).unwrap()
}

fn build(text: &str) -> Result<BuildOptions, Rejection> {
    build_in(text, facts(), &environment(), Path::new(PROJECT))
}

fn native_exe() -> BuildOptions {
    BuildOptions {
        flags: 0x281,
        image_version: (1, 0),
        subsystem_version: (4, 0),
        base_address: 0x40_0000,
        runtime_library: "MSVBVM60.DLL",
        output: PathBuf::from(r"C:\work\app\Thing.exe"),
        product_directory: PathBuf::from(r"C:\VB98"),
        c2_switches: None,
        link_switches: None,
        type_library: None,
        native_library: Some(PathBuf::from(r"C:\VB98\VBAEXE6.LIB")),
    }
}

#[test]
fn a_native_program_with_default_settings() {
    assert_eq!(build("Type=Exe\n"), Ok(native_exe()));
}

#[test]
fn a_pcode_library_with_server_support() {
    let text = "Type=OleDll\nCompilationType=-1\nBoundsCheck=-1\nMajorVer=3\nMinorVer=14\n\
DllBaseAddress=&H20000000\nThreadingModel=1\nServerSupportFiles=1\nExeName32=\"Lib.dll\"\n\
Path32=\"..\\out\"\n[VBCompiler]\nC2Switches=/c\nLinkSwitches=/l\n";
    let public = SourceFacts { has_public_object: true, ..facts() };
    assert_eq!(
        build_in(text, public, &environment(), Path::new(PROJECT)),
        Ok(BuildOptions {
            flags: 0x8002,
            image_version: (3, 14),
            base_address: 0x2000_0000,
            output: PathBuf::from(r"C:\work\out\Lib.dll"),
            c2_switches: Some("/c".into()),
            link_switches: Some("/l".into()),
            type_library: Some(PathBuf::from(r"C:\work\out\Lib.TLB")),
            native_library: None,
            ..native_exe()
        })
    );
    // Without a public object there is nothing to describe.
    assert_eq!(build(text).unwrap().type_library, None);
}

#[test]
fn every_switch_has_its_bit() {
    let flag_of = |line: &str| build(&format!("Type=Exe\nOptimizationType=2\n{line}\n")).unwrap().flags;
    assert_eq!(flag_of(""), 0x1);
    assert_eq!(flag_of("FavorPentiumPro(tm)=-1"), 0x2001);
    assert_eq!(flag_of("CodeViewDebugInfo=-1"), 0x5);
    assert_eq!(flag_of("NoAliasing=-1"), 0x101);
    assert_eq!(flag_of("BoundsCheck=-1"), 0x1001);
    assert_eq!(flag_of("OverflowCheck=-1"), 0x401);
    assert_eq!(flag_of("FlPointCheck=-1"), 0x801);
    assert_eq!(flag_of("FDIVCheck=-1"), 0x4001);
    assert_eq!(flag_of("UnroundedFP=-1"), 0x10001);
    assert_eq!(build("Type=Exe\nOptimizationType=1\n").unwrap().flags, 0x81);
}

#[test]
fn the_learning_edition_builds_pcode_only() {
    let learning = BuildEnvironment { edition: Edition::Learning, ..environment() };
    let options = build_in("Type=Exe\nCompilationType=0\nBoundsCheck=-1\n", facts(), &learning, Path::new(PROJECT));
    assert_eq!(options, Ok(BuildOptions { flags: 0, native_library: None, ..native_exe() }));
}

#[test]
fn multithreading_by_project_type() {
    let threaded = |text: &str| build(&format!("CompilationType=-1\n{text}")).unwrap().flags & 0x8000 != 0;
    assert!(!threaded("Type=Exe\nThreadPerObject=1\nMaxNumberOfThreads=8"));
    assert!(!threaded("Type=OleExe"));
    assert!(threaded("Type=OleExe\nMaxNumberOfThreads=2"));
    assert!(threaded("Type=OleExe\nThreadPerObject=-1"));
    assert!(!threaded("Type=Control\nMaxNumberOfThreads=8"));
    assert!(threaded("Type=Control\nThreadingModel=1"));
}

#[test]
fn rejections_and_their_messages() {
    let unlicensed = BuildEnvironment { edition: Edition::Unlicensed, ..environment() };
    let rejected = build_in("Type=Exe\n", facts(), &unlicensed, Path::new(PROJECT)).unwrap_err();
    assert_eq!((rejected.clone(), rejected.message_id()), (Rejection::Unlicensed, None));

    let check = |text: &str, facts: SourceFacts, expected: Rejection, id: u32| {
        assert_eq!(build_in(text, facts, &environment(), Path::new(PROJECT)), Err(expected.clone()), "{text}");
        assert_eq!(expected.message_id(), Some(id));
    };
    for member in ["Form=a.frm", "UserControl=a.ctl", "PropertyPage=a.pag", "UserDocument=a.dob"] {
        check(&format!("Type=Exe\nUnattended=-1\n{member}\n"), facts(), Rejection::UnattendedWithUserInterface, 23244);
    }
    let visual = SourceFacts { has_visual_designer: true, ..facts() };
    check("Type=Exe\nUnattended=-1\nDesigner=a.dsr\n", visual, Rejection::UnattendedWithUserInterface, 23244);
    assert!(build("Type=Exe\nUnattended=-1\nModule=M; m.bas\nDesigner=a.dsr\n").is_ok());

    check("Type=OleExe\nUnattended=-1\nRetained=1\n", facts(), Rejection::RetainedNotAllowed, 23247);
    assert!(build("Type=OleDll\nUnattended=-1\nRetained=1\n").is_ok());

    let nothing = SourceFacts { has_creatable_component: false, ..facts() };
    check("Type=OleDll\n", nothing, Rejection::NoCreatableComponent, 23243);
    check("Type=OleExe\n", nothing, Rejection::NoCreatableComponent, 23243);
    check("Type=Control\n", nothing, Rejection::NoPublicUserControl, 23305);
    assert!(build_in("Type=Exe\n", nothing, &environment(), Path::new(PROJECT)).is_ok());

    let no_main = SourceFacts { has_sub_main: false, ..facts() };
    check("Type=Exe\n", no_main, Rejection::MissingStartup, 23050);
    check("Type=Exe\nStartup=\"Gone\"\n", no_main, Rejection::MissingStartup, 23050);
    check("Type=OleExe\n", no_main, Rejection::MissingStartup, 23050);
    check("Type=OleDll\n", no_main, Rejection::MissingSubMain, 23222);
    assert!(build_in("Type=OleDll\nStartup=\"(None)\"\n", no_main, &environment(), Path::new(PROJECT)).is_ok());
    let form = SourceFacts { startup_form_exists: true, ..no_main };
    assert!(build_in("Type=Exe\nStartup=\"Form1\"\n", form, &environment(), Path::new(PROJECT)).is_ok());
    assert!(build("Type=Exe\nStartup=\"Gone\"\n").is_ok());

    let public = SourceFacts { has_public_object: true, ..facts() };
    for name in ["x.tlb", "x.Vbr"] {
        check(
            &format!("Type=Exe\nServerSupportFiles=1\nExeName32={name}\n"),
            public,
            Rejection::OutputNameTaken(Path::new(r"C:\work\app").join(name)),
            23017,
        );
    }
}

#[test]
fn an_output_file_that_cannot_be_written_rejects_the_build() {
    let directory = std::env::temp_dir().join(format!("vb6-make-options-{}", std::process::id()));
    std::fs::create_dir_all(directory.join("Busy.exe")).unwrap();
    let file = directory.join("Free.exe");
    std::fs::write(&file, b"x").unwrap();

    assert_eq!(check_output_writable(&directory.join("Absent.exe")), Ok(()));
    assert_eq!(check_output_writable(&file), Ok(()));
    let busy = directory.join("Busy.exe");
    assert_eq!(check_output_writable(&busy), Err(Rejection::OutputInUse(busy.clone())));
    assert_eq!(Rejection::OutputInUse(busy.clone()).message_id(), Some(23029));
    let project = directory.join("Busy.vbp");
    assert_eq!(
        build_in("Type=Exe\n", facts(), &environment(), &project),
        Err(Rejection::OutputInUse(busy))
    );
    #[cfg(windows)]
    {
        let held = std::fs::File::open(&file).unwrap();
        assert_eq!(check_output_writable(&file), Err(Rejection::OutputInUse(file.clone())));
        drop(held);
    }
    std::fs::remove_dir_all(&directory).unwrap();
}

#[test]
fn output_paths() {
    let output = |text: &str| build(text).unwrap().output;
    let path = |p: &str| PathBuf::from(p);
    assert_eq!(output("Type=OleDll\nStartup=\"(None)\"\n"), path(r"C:\work\app\Thing.dll"));
    assert_eq!(output("Type=Control\nStartup=\"(None)\"\nPath32=out\n"), path(r"C:\work\app\Thing.ocx"));
    assert_eq!(output("ExeName32=\"a.exe\"\n"), path(r"C:\work\app\a.exe"));
    assert_eq!(output("ExeName32=\"sub\\a.exe\"\n"), path(r"C:\work\app\sub\a.exe"));
    assert_eq!(output("ExeName32=\"sub\\a.exe\"\nPath32=\"D:\\o\"\n"), path(r"D:\o\a.exe"));
    assert_eq!(output("ExeName32=a.exe\nPath32=\"\\top\"\n"), path(r"C:\top\a.exe"));
    assert_eq!(output("ExeName32=a.exe\nPath32=\"C:rel\"\n"), path(r"C:\work\app\rel\a.exe"));
    assert_eq!(output("ExeName32=a.exe\nPath32=\"..\\..\\o\"\n"), path(r"C:\o\a.exe"));
}

#[test]
fn the_command_line_replaces_name_and_directory() {
    let options = |requested: Option<&str>, directory: Option<&str>| {
        let environment = BuildEnvironment {
            requested_output: requested.map(String::from),
            output_directory: directory.map(PathBuf::from),
            ..environment()
        };
        build_in("ExeName32=a.exe\n", facts(), &environment, Path::new(PROJECT)).unwrap().output
    };
    assert_eq!(options(Some(r"D:\x\tool"), None), PathBuf::from(r"D:\x\tool.exe"));
    assert_eq!(options(None, Some(r"E:\dist")), PathBuf::from(r"E:\dist\a.exe"));
    assert_eq!(options(Some(r"D:\x\tool.EXE"), Some(r"E:\dist")), PathBuf::from(r"E:\dist\tool.EXE"));
}

#[test]
fn extensions_are_added_to_requested_names() {
    let name = |n: &str| output_file_name(n, ProjectType::OleDll);
    assert_eq!(name("a"), "a.dll");
    assert_eq!(name("a."), "a.dll");
    assert_eq!(name("a.DLL"), "a.DLL");
    assert_eq!(name("a.exe"), "a.exe.dll");
    assert_eq!(name(".dll"), ".dll.dll");
}

#[test]
fn the_title_falls_back_to_the_project_file_name() {
    let title = |text: &str, path: &str| {
        let settings = ProjectSettings::read(
            ProjectType::Exe,
            &ProjectText::parse(text).unwrap(),
            Edition::Professional,
        );
        application_title(Path::new(path), &settings, encoding_rs::WINDOWS_1252)
    };
    assert_eq!(title("Title=\"Shown\"", PROJECT), "Shown");
    assert_eq!(title("", PROJECT), "Thing");
    assert_eq!(title("", &format!(r"C:\{}.vbp", "n".repeat(45))), "n".repeat(39));
    assert_eq!(title(&format!("Title=\"{}\"", "t".repeat(45)), PROJECT), "t".repeat(39));
}

#[test]
fn the_form_that_gives_the_program_its_icon() {
    let form = |name, first_entry, can_start| FormEntry { name, first_entry, can_start };
    let forms = [form("Main", true, true), form("About", false, true), form("Child", false, false)];
    let none = Startup::SubMain;
    assert_eq!(icon_form(&forms, None, &none), Some(0));
    assert_eq!(icon_form(&forms, Some("ABOUT"), &none), Some(1));
    assert_eq!(icon_form(&forms, Some("child"), &none), Some(2));
    assert_eq!(icon_form(&forms, Some("Gone"), &Startup::Form("About".into())), Some(0));

    let later = [form("Main", false, true), form("About", false, true), form("Child", false, false)];
    assert_eq!(icon_form(&later, None, &none), None);
    assert_eq!(icon_form(&later, None, &Startup::Nothing), None);
    assert_eq!(icon_form(&later, Some("main"), &Startup::Form("About".into())), Some(0));
    assert_eq!(icon_form(&later, None, &Startup::Form("about".into())), Some(1));
    assert_eq!(icon_form(&later, None, &Startup::Form("Child".into())), None);
    assert_eq!(icon_form(&later, None, &Startup::Form("Gone".into())), None);

    // A first entry that cannot start a program is not chosen, even when named.
    let first_cannot = [form("Child", true, false)];
    assert_eq!(icon_form(&first_cannot, Some("Child"), &none), None);
    assert_eq!(icon_form(&[], Some("Main"), &Startup::Form("Main".into())), None);
}
