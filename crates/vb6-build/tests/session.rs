use std::collections::HashSet;
use std::io;

use vb6_build::{
    link_command_line, BuildError, BuildHost, BuildOptions, BuildSession, C2SwitchesTooLong,
    EmitError, FullPath, IntermediateEmitter, IntermediateJob, MissingEmitter, ModuleSource,
    ObjectNameError, ProgramWriter, Tool, ToolError,
};

#[derive(Default)]
struct Host {
    log: Vec<String>,
    existing: HashSet<Vec<u8>>,
    everything_exists: bool,
    temp_missing: bool,
    failing_tool: Option<Tool>,
    command_lines: Vec<Vec<u8>>,
}

fn text(bytes: &[u8]) -> String {
    String::from_utf8(bytes.to_vec()).unwrap()
}

impl BuildHost for Host {
    fn full_path(&mut self, path: &[u8]) -> io::Result<FullPath> {
        if path == b"bad" {
            return Err(io::Error::other("bad path"));
        }
        let cut = path.iter().rposition(|&b| b == b'\\').map(|i| i + 1);
        Ok(match cut {
            Some(cut) => FullPath {
                directory: path[..cut].to_vec(),
                file: path[cut..].to_vec(),
            },
            None => FullPath {
                directory: b"C:\\cwd\\".to_vec(),
                file: path.to_vec(),
            },
        })
    }
    fn exists(&mut self, path: &[u8]) -> bool {
        self.everything_exists || self.existing.contains(path)
    }
    fn is_directory(&mut self, _: &[u8]) -> bool {
        !self.temp_missing
    }
    fn temp_dir(&mut self) -> io::Result<Vec<u8>> {
        Ok(b"T:\\".to_vec())
    }
    fn current_dir(&mut self) -> io::Result<Vec<u8>> {
        Ok(b"C:\\cwd".to_vec())
    }
    fn process_id(&mut self) -> u32 {
        0
    }
    fn tick_count(&mut self) -> u32 {
        1
    }
    fn run_tool(&mut self, tool: Tool, search: &[u8], line: &[u8]) -> Result<(), ToolError> {
        self.log
            .push(format!("run {} in {}", tool.file_name(), text(search)));
        self.command_lines.push(line.to_vec());
        if self.failing_tool == Some(tool) {
            return Err(ToolError::Silent {
                tool: tool.file_name().into(),
            });
        }
        Ok(())
    }
    fn delete_file(&mut self, path: &[u8]) -> io::Result<()> {
        self.log.push(format!("delete {}", text(path)));
        Err(io::Error::other("ignored"))
    }
    fn bind_image(&mut self, path: &[u8]) {
        self.log.push(format!("bind {}", text(path)));
    }
}

#[derive(Default)]
struct Emitter {
    jobs: Vec<(u16, String, String, String, u32)>,
    failure: Option<EmitError>,
}

impl IntermediateEmitter for Emitter {
    fn emit(&mut self, job: &IntermediateJob<'_>) -> Result<(), EmitError> {
        self.jobs.push((
            job.module_index,
            text(&job.files[0]),
            text(job.source),
            text(job.object),
            job.flags,
        ));
        self.failure.clone().map_or(Ok(()), Err)
    }
}

#[derive(Default)]
struct Writer {
    log: Vec<String>,
    fail_object: bool,
    fail_type_library: bool,
}

impl ProgramWriter for Writer {
    fn write_object(&mut self, path: &[u8]) -> Result<(), String> {
        self.log.push(format!("object {}", text(path)));
        if self.fail_object {
            return Err("no object".into());
        }
        Ok(())
    }
    fn write_type_library(&mut self, path: &[u8]) -> Result<(), String> {
        self.log.push(format!("typelib {}", text(path)));
        if self.fail_type_library {
            return Err("no typelib".into());
        }
        Ok(())
    }
}

fn options() -> BuildOptions {
    BuildOptions {
        native: true,
        output_path: b"C:\\o\\App.exe".to_vec(),
        tool_dir: b"C:\\vb".to_vec(),
        ..Default::default()
    }
}

fn modules() -> [ModuleSource; 2] {
    [
        ModuleSource {
            source_name: Some(b"Form1.frm".to_vec()),
        },
        ModuleSource { source_name: None },
    ]
}

fn deletes(prefix: &str) -> Vec<String> {
    ["GL", "SY", "EX", "IN", "DB"]
        .iter()
        .map(|e| format!("delete {prefix}{e}"))
        .collect()
}

const FIRST: &str = "T:\\VB000437";
const SECOND: &str = "T:\\VB000438";

fn compiled(options: BuildOptions) -> (BuildSession, Host) {
    let mut session = BuildSession::new(options);
    let mut host = Host::default();
    session
        .compile_modules(&mut host, &mut Emitter::default(), &modules())
        .unwrap();
    host.log.clear();
    host.command_lines.clear();
    (session, host)
}

#[test]
fn compiles_each_module_and_removes_its_intermediate_files() {
    let mut session = BuildSession::new(options());
    let mut host = Host::default();
    let mut emitter = Emitter::default();
    session
        .compile_modules(&mut host, &mut emitter, &modules())
        .unwrap();

    assert_eq!(
        emitter.jobs,
        [
            (
                0,
                format!("{FIRST}GL"),
                "Form1.frm".into(),
                "C:\\o\\Form1.OBJ".into(),
                0x14
            ),
            (
                1,
                format!("{SECOND}GL"),
                "noname.bas".into(),
                "C:\\o\\noname.OBJ".into(),
                0x14
            ),
        ]
    );
    let run = vec!["run C2.EXE in C:\\vb".to_string()];
    assert_eq!(
        host.log,
        [run.clone(), deletes(FIRST), run, deletes(SECOND)].concat()
    );
    assert_eq!(
        text(&host.command_lines[0]),
        format!("C2   -il \"{FIRST}\" -f \"Form1.frm\" -W 3 -Gy -G5 -Gs4096 -dos -Zl -Fo\"C:\\o\\Form1.OBJ\" -QIfdiv -ML -basic")
    );
    assert_eq!(
        session.objects(),
        [b"C:\\o\\Form1.OBJ".to_vec(), b"C:\\o\\noname.OBJ".to_vec()]
    );
}

#[test]
fn p_code_build_compiles_nothing() {
    let mut session = BuildSession::new(BuildOptions {
        native: false,
        ..options()
    });
    let mut host = Host::default();
    session
        .compile_modules(&mut host, &mut MissingEmitter, &modules())
        .unwrap();
    assert!(host.log.is_empty() && session.objects().is_empty());
}

#[test]
fn kept_temporary_files_are_not_removed() {
    let mut session = BuildSession::new(BuildOptions {
        keep_temporary_files: true,
        ..options()
    });
    let mut host = Host::default();
    session
        .compile_modules(&mut host, &mut Emitter::default(), &modules())
        .unwrap();
    session.link(&mut host, &mut Writer::default()).unwrap();
    assert_eq!(
        host.log,
        [
            "run C2.EXE in C:\\vb",
            "run C2.EXE in C:\\vb",
            "run LINK.EXE in C:\\vb",
            "bind C:\\o\\App.exe",
        ]
    );
}

#[test]
fn a_missing_temporary_directory_falls_back_to_the_current_one() {
    let mut session = BuildSession::new(options());
    let mut host = Host {
        temp_missing: true,
        ..Default::default()
    };
    let mut emitter = Emitter::default();
    session
        .compile_modules(&mut host, &mut emitter, &modules()[..1])
        .unwrap();
    assert_eq!(emitter.jobs[0].1, "C:\\cwd\\VB000437GL");
}

#[test]
fn emit_failures_keep_or_remove_the_files_by_stage() {
    for (failure, log) in [
        (EmitError::Open("a".into()), deletes(FIRST)),
        (EmitError::Compile("b".into()), Vec::new()),
        (EmitError::Finish("c".into()), deletes(FIRST)),
    ] {
        let mut session = BuildSession::new(options());
        let mut host = Host::default();
        let mut emitter = Emitter {
            failure: Some(failure.clone()),
            ..Default::default()
        };
        let result = session.compile_modules(&mut host, &mut emitter, &modules());
        assert!(matches!(result, Err(BuildError::Emit(e)) if e == failure));
        assert_eq!(host.log, log);
        assert_eq!(emitter.jobs.len(), 1);
        assert!(session.objects().is_empty());
    }
}

#[test]
fn a_failed_code_generator_removes_the_files_and_keeps_no_object() {
    let mut session = BuildSession::new(options());
    let mut host = Host {
        failing_tool: Some(Tool::CodeGenerator),
        ..Default::default()
    };
    let result = session.compile_modules(&mut host, &mut Emitter::default(), &modules());
    assert!(
        matches!(result, Err(BuildError::Tool(ToolError::Silent { tool })) if tool == "C2.EXE")
    );
    assert_eq!(
        host.log,
        [vec!["run C2.EXE in C:\\vb".to_string()], deletes(FIRST)].concat()
    );
    assert!(session.objects().is_empty());
}

#[test]
fn over_long_switches_stop_before_the_code_generator() {
    let mut session = BuildSession::new(BuildOptions {
        c2_switches: vec![b'x'; 996],
        ..options()
    });
    let mut host = Host::default();
    let result = session.compile_modules(&mut host, &mut Emitter::default(), &modules());
    assert!(matches!(
        result,
        Err(BuildError::Switches(C2SwitchesTooLong))
    ));
    assert!(host.log.is_empty());
}

#[test]
fn an_unusable_module_name_stops_the_build() {
    let mut session = BuildSession::new(options());
    let mut host = Host::default();
    let mut emitter = Emitter::default();
    let module = ModuleSource {
        source_name: Some(b"C:\\src\\".to_vec()),
    };
    let result = session.compile_modules(&mut host, &mut emitter, &[module]);
    assert!(matches!(
        result,
        Err(BuildError::ObjectName(ObjectNameError::NoFileName))
    ));
    assert!(emitter.jobs.is_empty() && host.log.is_empty());
}

#[test]
fn abort_removes_the_module_objects_only() {
    let (session, mut host) = compiled(options());
    session.abort(&mut host);
    assert_eq!(
        host.log,
        ["delete C:\\o\\Form1.OBJ", "delete C:\\o\\noname.OBJ"]
    );
}

#[test]
fn abort_keeps_the_objects_when_asked() {
    let (session, mut host) = compiled(BuildOptions {
        keep_temporary_files: true,
        ..options()
    });
    session.abort(&mut host);
    assert!(host.log.is_empty());
}

const CLEANUP: [&str; 3] = [
    "delete C:\\o\\Form1.OBJ",
    "delete C:\\o\\noname.OBJ",
    "delete C:\\o\\App.OBJ",
];

#[test]
fn link_runs_binds_and_cleans_up() {
    let options = BuildOptions {
        type_library_path: Some(b"C:\\o\\App.tlb".to_vec()),
        ..options()
    };
    let (session, mut host) = compiled(options.clone());
    let objects = session.objects().to_vec();
    let mut writer = Writer::default();
    session.link(&mut host, &mut writer).unwrap();

    assert_eq!(
        writer.log,
        ["object C:\\o\\App.OBJ", "typelib C:\\o\\App.tlb"]
    );
    assert_eq!(
        host.command_lines,
        [link_command_line(&options, &objects, b"C:\\o\\App.OBJ")]
    );
    let mut expected = vec!["run LINK.EXE in C:\\vb", "bind C:\\o\\App.exe"];
    expected.extend(CLEANUP);
    assert_eq!(host.log, expected);
}

#[test]
fn the_program_object_avoids_a_taken_name() {
    let (session, mut host) = compiled(options());
    host.existing.insert(b"C:\\o\\App.OBJ".to_vec());
    let mut writer = Writer::default();
    session.link(&mut host, &mut writer).unwrap();
    assert_eq!(writer.log, ["object C:\\o\\App1.OBJ"]);
}

#[test]
fn a_failed_link_does_not_bind_but_cleans_up() {
    let (session, mut host) = compiled(options());
    host.failing_tool = Some(Tool::Linker);
    let result = session.link(&mut host, &mut Writer::default());
    assert!(matches!(result, Err(BuildError::Tool(_))));
    let mut expected = vec!["run LINK.EXE in C:\\vb"];
    expected.extend(CLEANUP);
    assert_eq!(host.log, expected);
}

#[test]
fn a_failed_object_write_skips_the_rest() {
    let (session, mut host) = compiled(BuildOptions {
        type_library_path: Some(b"t".to_vec()),
        ..options()
    });
    let mut writer = Writer {
        fail_object: true,
        ..Default::default()
    };
    let result = session.link(&mut host, &mut writer);
    assert!(matches!(result, Err(BuildError::Object(e)) if e == "no object"));
    assert_eq!(writer.log, ["object C:\\o\\App.OBJ"]);
    assert_eq!(host.log, CLEANUP);
}

#[test]
fn a_failed_type_library_write_does_not_link() {
    let (session, mut host) = compiled(BuildOptions {
        type_library_path: Some(b"t".to_vec()),
        ..options()
    });
    let mut writer = Writer {
        fail_type_library: true,
        ..Default::default()
    };
    let result = session.link(&mut host, &mut writer);
    assert!(matches!(result, Err(BuildError::TypeLibrary(e)) if e == "no typelib"));
    assert_eq!(host.log, CLEANUP);
}

#[test]
fn running_out_of_names_removes_only_the_module_objects() {
    let (session, mut host) = compiled(options());
    host.everything_exists = true;
    let mut writer = Writer::default();
    let result = session.link(&mut host, &mut writer);
    assert!(matches!(
        result,
        Err(BuildError::ObjectName(ObjectNameError::Exhausted))
    ));
    assert!(writer.log.is_empty());
    assert_eq!(
        host.log,
        ["delete C:\\o\\Form1.OBJ", "delete C:\\o\\noname.OBJ",]
    );
}

#[test]
fn an_unusable_output_path_runs_nothing() {
    let session = BuildSession::new(BuildOptions {
        output_path: b"bad".to_vec(),
        ..options()
    });
    let mut host = Host::default();
    let mut writer = Writer::default();
    let result = session.link(&mut host, &mut writer);
    assert!(matches!(result, Err(BuildError::Path(_))));
    assert!(writer.log.is_empty() && host.log.is_empty());
}
