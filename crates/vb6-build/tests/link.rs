use vb6_build::{link_command_line, BuildOptions, Version};

fn options() -> BuildOptions {
    BuildOptions {
        output_path: b"C:\\o\\App.exe".to_vec(),
        base_address: 0x40_0000,
        subsystem_version: Version { major: 4, minor: 0 },
        version: Version { major: 1, minor: 2 },
        runtime_library: Some(b"C:\\vb\\rt.lib".to_vec()),
        ..Default::default()
    }
}

fn line(options: &BuildOptions) -> String {
    let objects = [b"C:\\o\\Form1.OBJ".to_vec(), b"C:\\o\\Module1.OBJ".to_vec()];
    String::from_utf8(link_command_line(options, &objects, b"C:\\o\\App.OBJ")).unwrap()
}

const OBJECTS: &str = "LINK \"C:\\o\\Form1.OBJ\" \"C:\\o\\Module1.OBJ\" \"C:\\o\\App.OBJ\" ";
const TAIL: &str = " /INCREMENTAL:NO /OPT:REF /MERGE:.rdata=.text /IGNORE:4078 ";

#[test]
fn p_code_executable_leaves_two_spaces_for_the_library() {
    assert_eq!(
        line(&options()),
        format!("{OBJECTS}   /ENTRY:__vbaS /OUT:\"C:\\o\\App.exe\" /BASE:0x400000 /SUBSYSTEM:WINDOWS,4.0 /VERSION:1.2  {TAIL}")
    );
}

#[test]
fn native_build_links_the_runtime_library() {
    let mut options = options();
    options.native = true;
    assert_eq!(
        line(&options),
        format!("{OBJECTS}\"C:\\vb\\rt.lib\" /ENTRY:__vbaS /OUT:\"C:\\o\\App.exe\" /BASE:0x400000 /SUBSYSTEM:WINDOWS,4.0 /VERSION:1.2  {TAIL}")
    );
}

#[test]
fn native_build_without_a_library() {
    let mut options = options();
    options.native = true;
    options.runtime_library = None;
    assert_eq!(
        line(&options),
        format!("{OBJECTS}   /ENTRY:__vbaS /OUT:\"C:\\o\\App.exe\" /BASE:0x400000 /SUBSYSTEM:WINDOWS,4.0 /VERSION:1.2  {TAIL}")
    );
}

#[test]
fn dll_console_debug_and_extra_switches() {
    let mut options = options();
    options.dll = true;
    options.console = true;
    options.debug_info = true;
    options.base_address = 0x1100_00AB;
    options.version = Version {
        major: u16::MAX,
        minor: 0,
    };
    options.link_switches = b"/MAP /X".to_vec();
    assert_eq!(
        line(&options),
        format!("{OBJECTS}   /ENTRY:__vbaS /OUT:\"C:\\o\\App.exe\" /BASE:0x110000ab /SUBSYSTEM:CONSOLE,4.0 /VERSION:65535.0 /DLL /DEBUG /DEBUGTYPE:CV{TAIL}/MAP /X")
    );
}

#[test]
fn debug_without_dll_and_no_module_objects() {
    let mut options = options();
    options.debug_info = true;
    assert_eq!(
        link_command_line(&options, &[], b"A.OBJ"),
        format!("LINK \"A.OBJ\"    /ENTRY:__vbaS /OUT:\"C:\\o\\App.exe\" /BASE:0x400000 /SUBSYSTEM:WINDOWS,4.0 /VERSION:1.2  /DEBUG /DEBUGTYPE:CV{TAIL}").into_bytes()
    );
}
