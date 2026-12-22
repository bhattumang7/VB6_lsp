#![cfg(windows)]

use vb6_build::{
    response_file_command_line, response_file_contents, run_program, run_tool, BuildHost,
    SystemHost, Tool, ToolError,
};

fn system_dir() -> Vec<u8> {
    format!("{}\\System32", std::env::var("SystemRoot").unwrap()).into_bytes()
}

fn cmd(line: &str) -> Result<(), ToolError> {
    run_program("cmd.exe", &system_dir(), line.as_bytes())
}

#[test]
fn success_discards_the_output() {
    assert!(cmd("CMD /c echo hello").is_ok());
}

#[test]
fn failure_with_output_returns_both_streams() {
    let result = cmd("CMD /c echo out& echo err>&2& exit 3");
    assert!(
        matches!(&result, Err(ToolError::Failed { tool, output })
            if tool == "cmd.exe" && output == b"out\r\nerr\r\n"),
        "{result:?}"
    );
}

#[test]
fn failure_without_output() {
    let result = cmd("CMD /c exit 3");
    assert!(
        matches!(&result, Err(ToolError::Silent { tool }) if tool == "cmd.exe"),
        "{result:?}"
    );
}

#[test]
fn missing_tool_is_named() {
    let dir = env!("CARGO_MANIFEST_DIR").as_bytes();
    for (tool, name) in [(Tool::Linker, "LINK.EXE"), (Tool::CodeGenerator, "C2.EXE")] {
        let result = run_tool(tool, dir, b"X");
        assert!(
            matches!(&result, Err(ToolError::Missing { tool }) if tool == name),
            "{result:?}"
        );
    }
}

#[test]
fn searches_each_directory_in_turn() {
    let dirs = [env!("CARGO_MANIFEST_DIR").as_bytes(), b";", &system_dir()].concat();
    assert!(run_program("cmd.exe", &dirs, b"CMD /c exit 0").is_ok());
}

#[test]
fn a_file_that_is_no_program_cannot_be_launched() {
    let dir = env!("CARGO_MANIFEST_DIR").as_bytes();
    let result = run_program("Cargo.toml", dir, b"X");
    assert!(
        matches!(&result, Err(ToolError::Launch { program, .. }) if program.ends_with("Cargo.toml")),
        "{result:?}"
    );
}

#[test]
fn only_the_linker_gets_a_response_file_for_a_long_line() {
    let line = format!("CMD /c rem {}", "x".repeat(40_000));
    assert!(matches!(cmd(&line), Err(ToolError::Launch { .. })));
}

/// A copy of the string finder under the linker's name: with one argument and
/// no input it finds nothing and fails without a word.
#[test]
fn a_long_linker_line_is_retried_through_a_response_file() {
    let dir = std::path::Path::new(env!("CARGO_TARGET_TMPDIR")).join("long-line");
    std::fs::create_dir_all(&dir).unwrap();
    let system = String::from_utf8(system_dir()).unwrap();
    std::fs::copy(format!("{system}\\findstr.exe"), dir.join("LINK.EXE")).unwrap();
    let marker = "z".repeat(40_000);
    let line = format!("LINK {marker}");
    let result = run_tool(
        Tool::Linker,
        dir.to_str().unwrap().as_bytes(),
        line.as_bytes(),
    );
    assert!(
        matches!(&result, Err(ToolError::Silent { tool }) if tool == "LINK.EXE"),
        "{result:?}"
    );

    let written = std::fs::read_dir(std::env::temp_dir())
        .unwrap()
        .filter_map(Result::ok)
        .map(|entry| entry.path())
        .filter(|path| {
            path.file_name()
                .is_some_and(|n| n.to_string_lossy().starts_with("LRP"))
        })
        .find(|path| std::fs::read(path).is_ok_and(|bytes| bytes == marker.as_bytes()))
        .expect("the response file stays on disk");
    std::fs::remove_file(written).unwrap();
}

#[test]
fn response_file_holds_everything_after_the_program_word() {
    assert_eq!(
        response_file_contents(b"LINK \"a.obj\" /X"),
        b"\"a.obj\" /X"
    );
    assert_eq!(response_file_contents(b"LINK"), b"");
    assert_eq!(
        response_file_command_line(b"C:\\t\\LRP1.tmp"),
        b"LINK @C:\\t\\LRP1.tmp"
    );
}

#[test]
fn system_host_splits_full_paths() {
    let mut host = SystemHost;
    let full = host.full_path(b"C:\\a\\.\\b\\..\\c.frm").unwrap();
    assert_eq!(full.directory, b"C:\\a\\");
    assert_eq!(full.file, b"c.frm");
    let full = host.full_path(b"C:\\a\\").unwrap();
    assert_eq!(full.directory, b"C:\\a\\");
    assert_eq!(full.file, b"");
}

#[test]
fn system_host_looks_at_and_removes_files() {
    let mut host = SystemHost;
    let dir = env!("CARGO_TARGET_TMPDIR");
    let path = format!("{dir}\\host-file").into_bytes();
    std::fs::write(std::path::Path::new(dir).join("host-file"), b"x").unwrap();
    assert!(host.exists(&path));
    assert!(!host.is_directory(&path));
    assert!(host.is_directory(dir.as_bytes()));
    // Binding something that is no image is silently ignored.
    host.bind_image(&path);
    host.delete_file(&path).unwrap();
    assert!(!host.exists(&path));
}
