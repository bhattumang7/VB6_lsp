//! The command line program, from its arguments to the files it leaves.
#![cfg(windows)]

mod build_support;
mod command_support;

use std::path::Path;
use std::process::{Command, Output};

use build_support::*;
use command_support::*;
use vb6_make::build::{bind_program, build, BuildInput};
use vb6_make::options::BuildEnvironment;
use vb6_make::settings::Edition;
use vb6_make::system;

const PROJECT: &str = "Type=Exe\r\nModule=Module1; Module1.bas\r\nStartup=\"Sub Main\"\r\n\
                       Name=\"Project1\"\r\nCompilationType=-1\r\n";
const MODULE: &str = "Attribute VB_Name = \"Module1\"\r\nSub Main()\r\n    Dim n As Long\r\n    n = 5\r\nEnd Sub\r\n";

/// An installation directory with the icon, the strings and the runtime.
fn installation(folder: &Folder) -> std::path::PathBuf {
    let directory = folder.path.join("installed");
    std::fs::create_dir_all(&directory).unwrap();
    let write = |name: &str, content: Vec<u8>| std::fs::write(directory.join(name), content).unwrap();
    let product = resources(&[(0x100, 1, icon())]);
    write(system::PRODUCT_FILE, library(0x40_0000, 0, (2, product.len() as u32), &product));
    let language = resources(&strings(&[
        (0xfc, "TSTENU.DLL"),
        (0xfd, "40C"),
        (0xfe, "TSTSEC.DLL"),
        (0xff, "410"),
        (0x7d1, "411"),
        (0x832, "NoSuchValueOfTheTests"),
        (0x841, "NoSuchLanguageOfTheTests"),
    ]));
    write(system::LANGUAGE_FILE, library(0x1000_0000, 0, (2, language.len() as u32), &language));
    write("MSVBVM60.DLL", runtime());
    directory
}

fn run(folder: &Folder, installed: &Path, edition: Option<&str>, arguments: &[&str]) -> Output {
    let mut command = Command::new(env!("CARGO_BIN_EXE_vb6-make"));
    command
        .args(arguments)
        .current_dir(&folder.path)
        .env(system::DIRECTORY_VARIABLE, installed)
        .env_remove(system::EDITION_VARIABLE);
    if let Some(edition) = edition {
        command.env(system::EDITION_VARIABLE, edition);
    }
    command.output().unwrap()
}

/// What the program reads from the machine, for the library to build with.
fn input(folder: &Folder, installed: &Path) -> BuildInput {
    let (code_page, code_page_id) = system::code_page().unwrap();
    let (language, environment_language) = system::languages(installed).unwrap();
    BuildInput {
        project_path: folder.path.join("Project1.vbp"),
        environment: BuildEnvironment {
            edition: Edition::Professional,
            product_directory: installed.to_path_buf(),
            requested_output: Some("expected.exe".into()),
            // Without it a bare name is written in the current directory.
            output_directory: Some(folder.path.clone()),
        },
        conditional_constants: None,
        default_icon: system::default_icon(installed).unwrap(),
        language,
        code_page,
        code_page_id,
        lcid: system::user_locale(),
        environment_language,
        project_id: Some([0xa1; 16]),
        library_id: Some([0xb2; 16]),
        new_identifier: system::new_identifier,
        timestamp: 0,
    }
}

fn places(bytes: &[u8], wanted: &[u8]) -> Vec<usize> {
    bytes.windows(wanted.len()).enumerate().filter(|(_, w)| *w == wanted).map(|(at, _)| at).collect()
}

#[test]
fn the_program_written_is_the_library_build_bound_to_the_installation() {
    let folder = Folder::new("command_make");
    let installed = installation(&folder);
    folder.write("Project1.vbp", PROJECT);
    folder.write("Module1.bas", MODULE);

    let before = system::timestamp();
    // The output takes the same name as the library's below, which the
    // program records.
    std::fs::create_dir_all(folder.path.join("out")).unwrap();
    let ran = run(
        &folder,
        &installed,
        Some("professional"),
        &["/make", "Project1.vbp", "expected.exe", "/outdir", "out", "/out", "build.log"],
    );
    let after = system::timestamp();
    assert_eq!(String::from_utf8_lossy(&ran.stderr), "");
    assert_eq!(ran.status.code(), Some(0));
    assert_eq!(
        std::fs::read(folder.path.join("build.log")).unwrap(),
        b"\r\nBuild of 'expected.exe' succeeded.\r\n"
    );
    let written = std::fs::read(folder.path.join("out").join("expected.exe")).unwrap();

    let time = dword(&written, dword(&written, 0x3C) as usize + 8);
    assert!((before..=after).contains(&time), "{before} {time} {after}");

    // The two identifiers are made anew by each run: find where they belong
    // and take them over.
    let mut input = input(&folder, &installed);
    input.timestamp = time;
    let output = build(&input).unwrap();
    let marked = std::fs::read(&output).unwrap();
    let identifier = |mark: u8| {
        let at = places(&marked, &[mark; 16]);
        assert!(!at.is_empty());
        let found: [u8; 16] = written[at[0]..at[0] + 16].try_into().unwrap();
        for &other in &at {
            assert_eq!(written[other..other + 16], found);
        }
        found
    };
    let (project_id, library_id) = (identifier(0xa1), identifier(0xb2));
    assert_ne!(project_id, library_id);
    assert_ne!(project_id, [0; 16]);
    assert_ne!(library_id, [0; 16]);
    input.project_id = Some(project_id);
    input.library_id = Some(library_id);
    let output = build(&input).unwrap();
    let unbound = std::fs::read(&output).unwrap();
    bind_program(&output, &system::import_search(&installed, input.code_page).unwrap()).unwrap();
    let expected = std::fs::read(&output).unwrap();
    assert_eq!(written, expected);

    // Bound: the slots hold the runtime's addresses.
    assert_ne!(written, unbound);
    let image = Image::read(&written);
    let imports = image.imports();
    let [(library, functions)] = imports.as_slice() else { panic!("{imports:?}") };
    assert_eq!(library, "MSVBVM60.DLL");
    let slots: Vec<(&str, u32)> =
        functions.iter().map(|(name, at)| (name.as_str(), image.dword(*at))).collect();
    assert_eq!(
        slots,
        [
            ("__vbaExceptHandler", RUNTIME_BASE + 0x1300),
            ("ProcCallEngine", RUNTIME_BASE + 0x1200),
            ("#100", RUNTIME_BASE + 0x1100),
        ]
    );
}

#[test]
fn a_failed_build_is_logged_and_exits_with_one() {
    let folder = Folder::new("command_failed");
    let installed = installation(&folder);
    folder.write("Project1.vbp", PROJECT);
    folder.write("Module1.bas", "Attribute VB_Name = \"Module1\"\r\nSub Other()\r\nEnd Sub\r\n");
    let ran = run(&folder, &installed, Some("Enterprise"), &["/m", "Project1", "/out", "build.log"]);
    assert_eq!(String::from_utf8_lossy(&ran.stderr), "");
    assert_eq!(ran.status.code(), Some(1));
    assert_eq!(
        std::fs::read(folder.path.join("build.log")).unwrap(),
        b"\r\nMust have startup form or Sub Main()\r\nBuild of 'Project1.exe' failed.\r\n"
    );
    assert!(!folder.path.join("Project1.exe").exists());

    // Without a log the message goes to the error stream.
    let ran = run(&folder, &installed, Some("learning"), &["/make", "Project1.vbp"]);
    assert_eq!(String::from_utf8_lossy(&ran.stderr), "Must have startup form or Sub Main()\n");
    assert_eq!(ran.status.code(), Some(1));
}

#[test]
fn what_cannot_be_done_is_said() {
    let folder = Folder::new("command_refused");
    let installed = installation(&folder);
    let said = |edition: Option<&str>, arguments: &[&str]| {
        let ran = run(&folder, &installed, edition, arguments);
        assert_eq!(ran.status.code(), Some(1), "{arguments:?}");
        String::from_utf8(ran.stderr).unwrap()
    };
    assert_eq!(
        said(None, &["/make", "Project1.vbp"]),
        "set VB6_EDITION to the licensed edition: learning, professional or enterprise\n"
    );
    assert_eq!(said(Some("deluxe"), &[]), "VB6_EDITION names no edition: deluxe\n");
    let edition = Some("professional");
    assert_eq!(
        said(edition, &["/make"]),
        "This command line argument requires a project, but none was specified.\n"
    );
    let only_make = "not supported: only /make builds, nothing runs or opens a project\n";
    assert_eq!(said(edition, &[]), only_make);
    assert_eq!(said(edition, &["Project1.vbp"]), only_make);
    assert_eq!(said(edition, &["/run", "Project1.vbp"]), only_make);
    assert_eq!(said(edition, &["/makedll", "Project1.vbp"]), "not supported yet: /makedll\n");
    assert_eq!(said(edition, &["/?"]), "not supported yet: the usage text\n");
    assert_eq!(
        said(edition, &["/bogus", "Project1.vbp"]),
        format!("Invalid command line argument 'bogus'.\n{only_make}")
    );

    // An installation without the files a build reads.
    let empty = folder.path.join("empty");
    std::fs::create_dir_all(&empty).unwrap();
    let ran = run(&folder, &empty, edition, &["/make", "Project1.vbp"]);
    assert_eq!(ran.status.code(), Some(1));
    assert_eq!(
        String::from_utf8(ran.stderr).unwrap(),
        format!(
            "cannot read {}; set VB6_DIRECTORY to the directory VB6 is installed in\n",
            empty.join("VB6IDE.DLL").display()
        )
    );
}
