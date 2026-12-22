use crate::{Ansi, BuildOptions};

const ENTRY_SYMBOL: &[u8] = b"__vbaS";

/// Writes the parts of the program that the linker is given or that go with it.
pub trait ProgramWriter {
    /// Writes the object file holding the program's data. A failed write leaves
    /// no file behind.
    fn write_object(&mut self, path: &[u8]) -> Result<(), String>;
    /// Writes the program's type library, if it has one, to a file.
    fn write_type_library(&mut self, path: &[u8]) -> Result<(), String>;
}

/// The linker's command line: the module objects, then the program's own
/// object, the runtime library and the switches.
pub fn link_command_line(
    options: &BuildOptions,
    module_objects: &[Ansi],
    program_object: &[u8],
) -> Ansi {
    let mut line = b"LINK ".to_vec();
    let mut add = |parts: &[&[u8]]| {
        for part in parts {
            line.extend_from_slice(part);
        }
    };
    for object in module_objects {
        add(&[b"\"", object, b"\" "]);
    }
    add(&[b"\"", program_object, b"\" "]);
    match options.runtime_library.as_deref() {
        Some(library) if options.native => add(&[b"\"", library, b"\""]),
        _ => add(&[b"  "]),
    }
    add(&[b" /ENTRY:", ENTRY_SYMBOL]);
    add(&[b" /OUT:\"", &options.output_path, b"\""]);
    let subsystem: &[u8] = if options.console {
        b"CONSOLE"
    } else {
        b"WINDOWS"
    };
    add(&[format!(" /BASE:0x{:x}", options.base_address).as_bytes()]);
    add(&[b" /SUBSYSTEM:", subsystem]);
    let subsystem_version = options.subsystem_version;
    let version = options.version;
    add(&[format!(
        ",{}.{} /VERSION:{}.{} ",
        subsystem_version.major, subsystem_version.minor, version.major, version.minor
    )
    .as_bytes()]);
    add(&[if options.dll { b"/DLL" } else { b"" }, b" "]);
    if options.debug_info {
        add(&[b"/DEBUG /DEBUGTYPE:CV"]);
    }
    add(&[b" /INCREMENTAL:NO /OPT:REF /MERGE:.rdata=.text /IGNORE:4078 "]);
    add(&[&options.link_switches]);
    line
}
