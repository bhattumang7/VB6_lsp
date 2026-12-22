//! The compatible component a project names.

mod build_support;

use build_support::*;
use vb6_make::build::{build, BuildError, Unsupported};
use vb6_make::options::Rejection;

const PCODE: &str = "Type=Exe\r\nModule=Module1; Module1.bas\r\nStartup=\"Sub Main\"\r\n\
                     Name=\"p\"\r\nCompilationType=-1\r\n";
const MAIN: &str = "Sub Main()\nEnd Sub\n";

fn project(test: &str, settings: &str) -> Folder {
    let folder = Folder::new(test);
    folder.write("p.vbp", &format!("{PCODE}{settings}"));
    folder.write("Module1.bas", MAIN);
    folder
}

fn failure(folder: &Folder) -> BuildError {
    let error = build(&folder.input("p.vbp")).unwrap_err();
    assert!(!folder.path.join("p.exe").exists());
    error
}

fn assert_unavailable(folder: &Folder, path: &str, settings: &str) {
    let error = failure(folder);
    assert_eq!(
        error.message(),
        Some(format!("Unable to set the version compatible component: {path}")),
        "{settings}"
    );
    match &error {
        BuildError::Rejected(rejection) => {
            assert_eq!(*rejection, Rejection::CompatibleComponent(path.to_owned()), "{settings}");
            assert_eq!(rejection.message_id(), Some(23264));
        }
        other => panic!("{settings}: {other:?}"),
    }
}

#[test]
fn binary_compatibility_needs_a_file_to_be_named() {
    let cases = [
        "CompatibleMode=\"2\"\r\n",
        "CompatibleMode=\"2\"\r\nCompatibleEXE32=\"\"\r\n",
        "CompatibleEXE32=\"\"\r\nVersionCompatible32=\"1\"\r\n",
    ];
    for (index, settings) in cases.iter().enumerate() {
        let folder = project(&format!("compat_unnamed{index}"), settings);
        assert_unavailable(&folder, "", settings);
    }
}

#[test]
fn a_named_file_that_cannot_be_opened_stops_the_load() {
    for (index, mode) in ["1", "2"].iter().enumerate() {
        let settings = format!("CompatibleMode=\"{mode}\"\r\nCompatibleEXE32=\"old/../a.exe\"\r\n");
        let folder = project(&format!("compat_missing{index}"), &settings);
        let path = folder.path.join("a.exe").to_string_lossy().into_owned();
        assert_unavailable(&folder, &path, &settings);
    }
    let settings = "CompatibleEXE32=\"a.exe\"\r\nVersionCompatible32=\"1\"\r\n";
    let folder = project("compat_implied", settings);
    let path = folder.path.join("a.exe").to_string_lossy().into_owned();
    assert_unavailable(&folder, &path, settings);
    // A folder is no file.
    let settings = "CompatibleMode=\"2\"\r\nCompatibleEXE32=\"inner\"\r\n";
    let folder = project("compat_folder", settings);
    std::fs::create_dir(folder.path.join("inner")).unwrap();
    let path = folder.path.join("inner").to_string_lossy().into_owned();
    assert_unavailable(&folder, &path, settings);
}

#[cfg(windows)]
#[test]
fn a_file_another_program_is_writing_cannot_be_opened() {
    let settings = "CompatibleMode=\"2\"\r\nCompatibleEXE32=\"a.exe\"\r\n";
    let folder = project("compat_busy", settings);
    let path = folder.path.join("a.exe");
    let _writer = std::fs::File::create(&path).unwrap();
    assert_unavailable(&folder, &path.to_string_lossy(), settings);
}

#[test]
fn reading_a_component_that_opens_is_not_supported() {
    for (index, mode) in ["1", "2"].iter().enumerate() {
        let settings = format!("CompatibleMode=\"{mode}\"\r\nCompatibleEXE32=\"a.exe\"\r\n");
        let folder = project(&format!("compat_present{index}"), &settings);
        folder.write("a.exe", "");
        match failure(&folder) {
            BuildError::Unsupported { part, name } => {
                assert_eq!(part, Unsupported::CompatibleComponent);
                assert_eq!(name, folder.path.join("a.exe").to_string_lossy());
            }
            other => panic!("{other:?}"),
        }
    }
}

#[test]
fn modes_that_need_no_file_build() {
    let cases = [
        // Project compatibility without a file.
        "CompatibleMode=\"1\"\r\n",
        // No compatibility, whatever is named.
        "CompatibleMode=\"0\"\r\nCompatibleEXE32=\"a.exe\"\r\n",
        "CompatibleMode=\"3\"\r\nCompatibleEXE32=\"a.exe\"\r\n",
        "CompatibleEXE32=\"a.exe\"\r\nVersionCompatible32=\"0\"\r\n",
        "VersionCompatible32=\"1\"\r\n",
    ];
    for (index, settings) in cases.iter().enumerate() {
        let folder = project(&format!("compat_none{index}"), settings);
        let built = build(&folder.input("p.vbp")).unwrap();
        assert_eq!(built, folder.path.join("p.exe"), "{settings}");
        assert!(built.exists());
    }
}
