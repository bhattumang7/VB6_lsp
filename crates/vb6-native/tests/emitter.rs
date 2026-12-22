mod common;

use std::path::PathBuf;

use common::*;
use vb6_build::{EmitError, IntermediateEmitter, IntermediateJob};
use vb6_native::*;

fn directory(test: &str) -> PathBuf {
    let dir = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join(test);
    std::fs::create_dir_all(&dir).unwrap();
    dir
}

fn files_in(dir: &std::path::Path) -> [Vec<u8>; 5] {
    ["GL", "SY", "EX", "IN", "DB"].map(|extension| {
        dir.join(format!("VB000001{extension}"))
            .to_str()
            .unwrap()
            .as_bytes()
            .to_vec()
    })
}

fn job<'a>(module_index: u16, files: &'a [Vec<u8>; 5], flags: u32) -> IntermediateJob<'a> {
    IntermediateJob {
        module_index,
        files,
        source: b"m.bas",
        object: b"m.OBJ",
        flags,
    }
}

#[test]
fn writes_the_five_files_of_the_asked_module() {
    let files = files_in(&directory("writes"));
    let wanted = module(Vec::new(), Vec::new());
    let mut emitter = NativeEmitter {
        modules: vec![Module::default(), wanted.clone()],
    };
    // Debug information is bit 1 of the option word.
    emitter.emit(&job(1, &files, 2)).unwrap();
    let flags = Flags {
        debug_info: true,
        ..Flags::default()
    };
    let expected = write_module(&wanted, flags, b"m.bas");
    let streams = [
        expected.globals,
        expected.symbols,
        expected.code,
        expected.initializers,
        expected.debug,
    ];
    for (file, stream) in files.iter().zip(streams) {
        let path = std::str::from_utf8(file).unwrap();
        assert_eq!(std::fs::read(path).unwrap(), stream.bytes());
    }
}

#[test]
fn a_file_that_cannot_be_created_is_an_open_failure() {
    let files = files_in(&directory("open").join("absent"));
    let mut emitter = NativeEmitter {
        modules: vec![Module::default()],
    };
    assert!(matches!(
        emitter.emit(&job(0, &files, 0)),
        Err(EmitError::Open(_))
    ));
}

#[test]
fn a_module_that_was_not_supplied_is_an_open_failure() {
    let files = files_in(&directory("missing"));
    let mut emitter = NativeEmitter::default();
    assert_eq!(
        emitter.emit(&job(3, &files, 0)),
        Err(EmitError::Open("there is no module 3".to_string()))
    );
}
