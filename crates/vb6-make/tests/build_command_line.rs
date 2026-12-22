//! The arguments of the product's command line.

use vb6_make::build::{parse_command_line, ArgumentError, CommandLine, CommandLineError, Mode};
use vb6_make::settings::Edition;

fn parse(line: &str) -> CommandLine {
    parse_command_line(line, Edition::Professional).unwrap()
}

fn some(text: &str) -> Option<String> {
    Some(text.to_owned())
}

fn invalid(arguments: &[&str]) -> Vec<ArgumentError> {
    arguments.iter().map(|a| ArgumentError((*a).to_owned())).collect()
}

#[test]
fn a_full_make() {
    assert_eq!(
        parse(r#"/MAKE "my app.vbp" out.exe /out "build log.txt" -outdir c:\bin /d A=1:B=-2"#),
        CommandLine {
            project: some("my app.vbp"),
            output_name: some("out.exe"),
            mode: Some(Mode::Make),
            conditional_constants: some("A=1:B=-2"),
            log_file: some("build log.txt"),
            output_directory: some(r"c:\bin"),
            ..CommandLine::default()
        }
    );
}

#[test]
fn modes() {
    for (line, mode, dll) in [
        ("/m p.vbp", Mode::Make, false),
        ("/r p.vbp", Mode::Run, false),
        ("/run p.vbp", Mode::Run, false),
        ("/runexit p.vbp", Mode::RunExit, false),
        ("/l p.vbp", Mode::Make, true),
        ("/makedll p.vbp", Mode::Make, true),
    ] {
        let result = parse(line);
        assert_eq!((result.mode, result.make_dll), (Some(mode), dll), "{line}");
    }
    let learning = parse_command_line("/makedll p.vbp", Edition::Learning).unwrap();
    assert_eq!((learning.mode, learning.invalid), (None, invalid(&["makedll"])));
    let second = parse("/make /run p.vbp");
    assert_eq!((second.mode, second.invalid), (Some(Mode::Make), invalid(&["run"])));
}

#[test]
fn invalid_arguments() {
    assert_eq!(parse("/zz p.vbp").invalid, invalid(&["zz"]));
    assert_eq!(parse("p.vbp extra").invalid, invalid(&["extra"]));
    assert_eq!(parse("/make p.vbp a b").invalid, invalid(&["b"]));
    let long = "x".repeat(0x105);
    assert_eq!(parse(&format!("/make p.vbp {long}")).invalid, invalid(&[&long]));
    assert_eq!(parse(&format!("/make p.vbp {}", &long[1..])).invalid, invalid(&[]));
    // A second `/d` is reported with the rest of the line, which is then read on.
    let twice = parse("/d A=1 /d x");
    assert_eq!(twice.conditional_constants, some("A=1"));
    assert_eq!(twice.invalid, invalid(&["d x"]));
    assert_eq!(twice.project, some("x"));
    assert_eq!(ArgumentError("zz".into()).message(), "Invalid command line argument 'zz'.");
}

#[test]
fn values_and_ends() {
    assert_eq!(parse("/d /make p.vbp").conditional_constants, some(""));
    assert_eq!(parse("/d /make p.vbp").mode, Some(Mode::Make));
    // Without a mode the log and the directory are dropped.
    assert_eq!(parse("p.vbp /out a /outdir b"), CommandLine { project: some("p.vbp"), ..CommandLine::default() });
    assert_eq!(parse("/make p.vbp /out").log_file, None);
    assert_eq!(parse("p.vbp /cmd one /two").command, some("one /two"));
    assert_eq!(parse("p.vbp /c x").command, some("x"));
    assert_eq!(parse("/bad /help"), CommandLine { help: true, ..CommandLine::default() });
    assert_eq!(parse("   "), CommandLine::default());
    assert_eq!(parse_command_line("/make", Edition::Professional), Err(CommandLineError));
}
