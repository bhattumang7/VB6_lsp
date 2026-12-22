use vb6_formats::vbp::ProjectType;
use vb6_make::project_writer::{
    reference_line, relative_path, DebugStartup, Part, ReferenceError, SavedProject, SavedSection,
};

fn ansi(text: &str) -> Vec<u8> {
    text.chars().map(|c| u8::try_from(u32::from(c)).unwrap_or(b'?')).collect()
}

fn defaults() -> SavedProject {
    SavedProject {
        kind: ProjectType::Exe,
        parts: Vec::new(),
        icon_form: None,
        startup: Some("Sub Main".into()),
        help_file: String::new(),
        require_license_key: false,
        upgrade_controls: true,
        title: String::new(),
        exe_name: String::new(),
        path: String::new(),
        command_line: String::new(),
        name: "Project1".into(),
        help_context: 0,
        description: String::new(),
        compatible_mode: 0,
        compatible_exe: None,
        version_compatible: false,
        major: 1,
        minor: 0,
        revision: 0,
        auto_increment: false,
        server_support_files: false,
        dll_base_address: 0x1100_0000,
        version_strings: Default::default(),
        constants: String::new(),
        p_code: false,
        optimization: 0,
        switches: [false; 8],
        automation_start: false,
        unattended: false,
        retained: false,
        thread_per_object: false,
        max_threads: 1,
        threading_model: 0,
        remove_unused_control_info: true,
        debug_startup: DebugStartup::Unset,
        use_existing_browser: true,
        sections: Vec::new(),
    }
}

fn lines(project: &SavedProject) -> Vec<String> {
    let bytes = project.write(&ansi);
    let text: String = bytes.iter().map(|&b| char::from(b)).collect();
    assert!(text.ends_with("\r\n"));
    text.strip_suffix("\r\n").unwrap().split("\r\n").map(str::to_string).collect()
}

const SWITCHES: [&str; 8] = [
    "FavorPentiumPro(tm)=0",
    "CodeViewDebugInfo=0",
    "NoAliasing=0",
    "BoundsCheck=0",
    "OverflowCheck=0",
    "FlPointCheck=0",
    "FDIVCheck=0",
    "UnroundedFP=0",
];

#[test]
fn a_project_with_nothing_set() {
    let mut expected = vec![
        "Type=Exe",
        "Startup=\"Sub Main\"",
        "Command32=\"\"",
        "Name=\"Project1\"",
        "HelpContextID=\"0\"",
        "CompatibleMode=\"0\"",
        "MajorVer=1",
        "MinorVer=0",
        "RevisionVer=0",
        "AutoIncrementVer=0",
        "ServerSupportFiles=0",
        "CompilationType=0",
        "OptimizationType=0",
    ];
    expected.extend(SWITCHES);
    expected.extend([
        "StartMode=0",
        "Unattended=0",
        "Retained=0",
        "ThreadPerObject=0",
        "MaxNumberOfThreads=1",
    ]);
    assert_eq!(lines(&defaults()), expected);
}

#[test]
fn every_setting() {
    let mut project = defaults();
    project.kind = ProjectType::OleDll;
    project.parts = vec![
        Part::Reference("*\\G{A}#2.0#0#..\\stdole2.tlb#OLE Automation".into()),
        Part::Object { id: "{B}#1.0#0".into(), file: Some("c.ocx".into()) },
        Part::Object { id: "*\\G{C}#1.0#0".into(), file: None },
        Part::Module { name: "modA".into(), path: "a.bas".into() },
        Part::Class { name: "clsB".into(), path: "b.cls".into() },
        Part::Form("f.frm".into()),
        Part::Designer("d.dsr".into()),
        Part::UserControl("u.ctl".into()),
        Part::PropertyPage("p.pag".into()),
        Part::UserDocument("u.dob".into()),
        Part::RelatedDocument("notes.txt".into()),
        Part::ResourceFile("r.res".into()),
    ];
    project.icon_form = Some("frmMain".into());
    project.startup = None;
    project.help_file = "h.hlp".into();
    project.require_license_key = true;
    project.upgrade_controls = false;
    project.title = "T".repeat(45);
    project.exe_name = "x.dll".into();
    project.path = "..\\out".into();
    project.command_line = "-a".into();
    project.help_context = -3;
    project.description = "Words".into();
    project.compatible_mode = 2;
    project.compatible_exe = Some("old.dll".into());
    project.version_compatible = true;
    project.major = 2;
    project.minor = 3;
    project.revision = 4;
    project.auto_increment = true;
    project.server_support_files = true;
    project.dll_base_address = 0x1ABC_0000;
    project.version_strings = ["c", "n", "d", "l", "t", "p"].map(String::from);
    project.constants = "A = 1 : B = 2".into();
    project.p_code = true;
    project.optimization = 2;
    project.switches = [true; 8];
    project.automation_start = true;
    project.unattended = true;
    project.retained = true;
    project.thread_per_object = true;
    project.max_threads = 4;
    project.threading_model = 0;
    project.remove_unused_control_info = false;
    project.debug_startup = DebugStartup::Part("clsB".into());
    project.use_existing_browser = false;
    project.sections = vec![
        SavedSection { name: "MS Transaction Server".into(), entries: vec![("AutoRefresh".into(), "1".into())] },
        SavedSection { name: "Empty".into(), entries: Vec::new() },
    ];
    let title = format!("Title=\"{}\"", "T".repeat(39));
    let expected = [
        "Type=OleDll",
        "Reference=*\\G{A}#2.0#0#..\\stdole2.tlb#OLE Automation",
        "Object={B}#1.0#0; c.ocx",
        "Object=*\\G{C}#1.0#0",
        "Module=modA; a.bas",
        "Class=clsB; b.cls",
        "Form=f.frm",
        "Designer=d.dsr",
        "UserControl=u.ctl",
        "PropertyPage=p.pag",
        "UserDocument=u.dob",
        "RelatedDoc=notes.txt",
        "ResFile32=\"r.res\"",
        "IconForm=\"frmMain\"",
        "Startup=\"(None)\"",
        "HelpFile=\"h.hlp\"",
        "RequireLicenseKey=1",
        "NoControlUpgrade=1",
        &title,
        "ExeName32=\"x.dll\"",
        "Path32=\"..\\out\"",
        "Command32=\"-a\"",
        "Name=\"Project1\"",
        "HelpContextID=\"-3\"",
        "Description=\"Words\"",
        "CompatibleMode=\"2\"",
        "CompatibleEXE32=\"old.dll\"",
        "VersionCompatible32=\"1\"",
        "MajorVer=2",
        "MinorVer=3",
        "RevisionVer=4",
        "AutoIncrementVer=1",
        "ServerSupportFiles=1",
        "DllBaseAddress=&H1abc0000",
        "VersionComments=\"c\"",
        "VersionCompanyName=\"n\"",
        "VersionFileDescription=\"d\"",
        "VersionLegalCopyright=\"l\"",
        "VersionLegalTrademarks=\"t\"",
        "VersionProductName=\"p\"",
        "CondComp=\"A = 1 : B = 2\"",
        "CompilationType=-1",
        "OptimizationType=2",
        "FavorPentiumPro(tm)=-1",
        "CodeViewDebugInfo=-1",
        "NoAliasing=-1",
        "BoundsCheck=-1",
        "OverflowCheck=-1",
        "FlPointCheck=-1",
        "FDIVCheck=-1",
        "UnroundedFP=-1",
        "StartMode=1",
        "Unattended=-1",
        "Retained=1",
        "ThreadPerObject=-1",
        "MaxNumberOfThreads=4",
        "ThreadingModel=0",
        "RemoveUnusedControlInfo=0",
        "DebugStartupOption=1",
        "DebugStartupComponent=clsB",
        "UseExistingBrowser=0",
        "",
        "[MS Transaction Server]",
        "AutoRefresh=1",
        "",
        "[Empty]",
    ];
    assert_eq!(lines(&project), expected);
}

#[test]
fn what_is_left_out() {
    let mut project = defaults();
    project.path = "sub".into();
    project.compatible_mode = 1;
    project.version_compatible = true;
    project.major = 0;
    project.retained = true;
    let written = lines(&project);
    let absent = ["Path32", "VersionCompatible32", "MajorVer", "MinorVer", "RevisionVer"];
    assert!(written.iter().all(|line| !absent.iter().any(|key| line.starts_with(key))));
    assert!(written.contains(&"Retained=0".to_string()));
}

#[test]
fn any_version_number_brings_all_three() {
    for (major, minor, revision) in [(0, 1, 0), (0, 0, 1)] {
        let mut project = defaults();
        (project.major, project.minor, project.revision) = (major, minor, revision);
        let written = lines(&project);
        let at = written.iter().position(|line| line.starts_with("MajorVer")).unwrap();
        assert_eq!(
            written[at..at + 3],
            [format!("MajorVer={major}"), format!("MinorVer={minor}"), format!("RevisionVer={revision}")]
        );
    }
}

#[test]
fn threading_model_is_written_when_it_differs_from_the_usual_one() {
    let has_model = |kind, unattended, model| {
        let mut project = defaults();
        (project.kind, project.unattended, project.threading_model) = (kind, unattended, model);
        lines(&project).into_iter().find(|line| line.starts_with("ThreadingModel"))
    };
    assert_eq!(has_model(ProjectType::Control, true, 1), None);
    assert_eq!(has_model(ProjectType::Control, false, 1), Some("ThreadingModel=1".into()));
    assert_eq!(has_model(ProjectType::Exe, true, 0), None);
}

#[test]
fn debugger_start_targets() {
    let written = |start| {
        let mut project = defaults();
        project.debug_startup = start;
        lines(&project).into_iter().filter(|line| line.starts_with("Debug")).collect::<Vec<_>>()
    };
    assert_eq!(written(DebugStartup::Wait), ["DebugStartupOption=0"]);
    assert_eq!(
        written(DebugStartup::Target { option: 3, target: Some("a.htm".into()) }),
        ["DebugStartupOption=3", "DebugStartupComponent=a.htm"]
    );
    assert_eq!(
        written(DebugStartup::Target { option: 2, target: None }),
        ["DebugStartupOption=2", "DebugStartupComponent=(null)"]
    );
}

#[test]
fn long_lines_lose_their_end() {
    let mut project = defaults();
    project.version_strings[0] = "x".repeat(2000);
    let bytes = project.write(&ansi);
    let start = bytes.windows(15).position(|w| w == b"VersionComments").unwrap();
    let mut expected = b"VersionComments=\"".to_vec();
    expected.resize(1023, b'x');
    expected.extend(b"\"\r\nCompilationType");
    assert_eq!(&bytes[start..start + expected.len()], expected);

    let mut project = defaults();
    project.help_file = "y".repeat(2000);
    let bytes = project.write(&ansi);
    let start = bytes.windows(8).position(|w| w == b"HelpFile").unwrap();
    let mut expected = b"HelpFile=\"".to_vec();
    expected.resize(1023, b'y');
    expected.extend(b"Command32=");
    assert_eq!(&bytes[start..start + expected.len()], expected);
}

#[test]
fn a_command_line_that_fills_its_room() {
    let command = |length: usize| {
        let mut project = defaults();
        project.command_line = "a".repeat(length);
        let bytes = project.write(&ansi);
        let start = bytes.windows(11).position(|w| w == b"Command32=\"").unwrap() + 11;
        let end = start + bytes[start..].windows(3).position(|w| w == b"\"\r\n").unwrap();
        bytes[start..end].to_vec()
    };
    assert_eq!(command(255), vec![b'a'; 255]);
    let mut overrun = vec![b'a'; 256];
    overrun.extend([0x70, 0x95, 0x45]);
    assert_eq!(command(256), overrun);
    assert_eq!(command(400), overrun);
}

#[test]
fn a_title_never_keeps_half_a_character() {
    let two_bytes = |text: &str| -> Vec<u8> {
        text.chars().flat_map(|c| if c == 'é' { vec![0x81, 0x40] } else { vec![c as u8] }).collect()
    };
    let mut project = defaults();
    project.title = "é".repeat(30);
    let bytes = project.write(&two_bytes);
    let start = bytes.windows(7).position(|w| w == b"Title=\"").unwrap() + 7;
    let mut expected = [0x81, 0x40].repeat(19);
    expected.extend(b"\"\r\n");
    assert_eq!(&bytes[start..start + expected.len()], expected);
}

#[test]
fn paths_relative_to_the_project() {
    let cases = [
        ("C:\\p\\a.bas", "C:\\p", "a.bas"),
        ("c:\\P\\sub\\a.bas", "C:\\p", "sub\\a.bas"),
        ("C:\\p\\a", "C:\\p\\q", "..\\a"),
        ("C:\\p\\a", "C:\\p\\q\\r", "..\\..\\a"),
        ("C:\\abc\\x", "C:\\ab", "..\\abc\\x"),
        ("C:\\x\\a", "C:\\", "x\\a"),
        ("D:\\p\\a", "C:\\p", "D:\\p\\a"),
        ("\\\\s\\one\\a", "\\\\s\\two", "\\\\s\\one\\a"),
        ("\\\\s\\one\\a", "\\\\S\\ONE\\d", "..\\a"),
    ];
    for (target, base, relative) in cases {
        assert_eq!(relative_path(target, base), relative, "{target} from {base}");
    }
}

const PROJECT_DIR: &str = r"C:\work\app";
const GUID: &str = "{00020430-0000-0000-C000-000000000046}";

fn unregistered(_: &str, _: u16, _: u16, _: u32) -> Option<String> {
    None
}

fn saved(value: &str) -> Result<String, ReferenceError> {
    reference_line(value, PROJECT_DIR, &unregistered)
}

#[test]
fn a_reference_is_written_again_from_its_parts() {
    // Upper case identifier, numbers without leading zeros in lower case, the
    // path made full and then relative, the description with what it holds.
    let value = "*\\G{000204ef-0000-0000-c000-000000000046}#000A.0B#00409#.\\lib\\..\\other/x.tlb#A # B";
    assert_eq!(
        saved(value).unwrap(),
        "*\\G{000204EF-0000-0000-C000-000000000046}#a.b#409#other\\x.tlb#A # B"
    );
    let line = |path: &str| format!("*\\G{GUID}#2.0#0#{path}#OLE Automation");
    let written = |path: &str| saved(&line(path)).unwrap();
    assert_eq!(written(r"..\..\Windows\SysWOW64\stdole2.tlb"), line(r"..\..\Windows\SysWOW64\stdole2.tlb"));
    assert_eq!(written(r"C:\work\app\sub\a.tlb"), line(r"sub\a.tlb"));
    assert_eq!(written(r"\work\a.tlb"), line(r"..\a.tlb"));
    assert_eq!(written(r"D:\a.tlb"), line(r"D:\a.tlb"));
    assert_eq!(written(r"\\server\share\a.tlb"), line(r"\\server\share\a.tlb"));
}

#[test]
fn reference_numbers_are_read_as_unsigned_hexadecimal() {
    let numbers = |major: &str, minor: &str, lcid: &str| {
        saved(&format!("*\\G{GUID}#{major}.{minor}#{lcid}#a.tlb#d")).unwrap()
    };
    let expected = |text: &str| format!("*\\G{GUID}#{text}#a.tlb#d");
    assert_eq!(numbers("", "", ""), expected("0.0#0"));
    assert_eq!(numbers(" +0x1F", "10002", "-1"), expected("1f.2#ffffffff"));
    assert_eq!(numbers("1", "0", "100000000"), expected("1.0#ffffffff"));
}

#[test]
fn a_value_that_is_no_library_reference_is_kept() {
    let no_brace = "*\\G00020430-0000-0000-C000-000000000046#2.0#0#a.tlb#d";
    let short_id = "*\\G{00020430}#2.0#0#a.tlb#d";
    let bad_number = format!("*\\G{GUID}#2.x#0#a.tlb#d");
    let bare_prefix = format!("*\\G{GUID}#2.0#0x#a.tlb#d");
    let no_description = format!("*\\G{GUID}#2.0#0#a.tlb");
    for value in [no_brace, short_id, &bad_number, &bare_prefix, &no_description, "a.tlb", ""] {
        assert_eq!(saved(value).unwrap(), value);
    }
}

#[test]
fn reference_forms_that_are_refused() {
    assert_eq!(saved("*\\A..\\other\\p.vbp"), Err(ReferenceError::Project));
    for path in ["", "C:a.tlb", r"sub.\a.tlb", "a.tlb "] {
        let value = format!("*\\G{GUID}#2.0#0#{path}#d");
        assert_eq!(saved(&value), Err(ReferenceError::Path), "{path:?}");
    }
}

#[test]
fn the_registered_file_takes_the_place_of_another_one() {
    let value = format!("*\\G{GUID}#2.1#9#..\\old\\a.tlb#d");
    let with = |file: String| {
        reference_line(&value, PROJECT_DIR, &|guid, major, minor, lcid| {
            assert_eq!((guid, major, minor, lcid), (GUID, 2, 1, 9));
            Some(file.clone())
        })
        .unwrap()
    };
    let line = |path: &str| format!("*\\G{GUID}#2.1#9#{path}#d");
    assert_eq!(with(r"C:\work\app\new.tlb".into()), line("new.tlb"));
    assert_eq!(with(r"C:\work\old\a.tlb".into()), line(r"..\old\a.tlb"));
    // The names are compared with their case.
    assert_eq!(with(r"C:\work\old\A.tlb".into()), line(r"..\old\A.tlb"));
    // The line with the registered file may have 259 units and no more.
    let room = 259 - line("").len() - r"D:\".len();
    let fits = format!(r"D:\{}", "n".repeat(room));
    assert_eq!(with(fits.clone()), line(&fits));
    assert_eq!(with(format!("{fits}n")), line(r"..\old\a.tlb"));
}
