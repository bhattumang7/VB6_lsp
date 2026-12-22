//! Every byte of the program made from a project of one standard module.

mod build_support;

use build_support::*;
use vb6_make::build::build;

const PROJECT: &str = "Type=Exe\r\nModule=Module1; Module1.bas\r\nStartup=\"Sub Main\"\r\n\
                       Name=\"Project1\"\r\nCompilationType=-1\r\n";
const MODULE: &str = "Attribute VB_Name = \"Module1\"
Sub Main()
    Dim n As Long
    n = 5
End Sub
";
const TIMESTAMP: u32 = 0x1234_5678;
/// Where the code section, the uninitialised data and the resources are loaded.
const TEXT: u32 = 0x40_1000;
const DATA: u32 = 0x40_2000;
const RESOURCES: u32 = 0x3000;

/// The program as a run of named pieces, each starting where the one before ends.
#[derive(Default)]
struct Pieces {
    pieces: Vec<(&'static str, usize, Vec<u8>)>,
    end: usize,
}

impl Pieces {
    fn add(&mut self, at: usize, name: &'static str, bytes: Vec<u8>) {
        assert_eq!(at, self.end, "{name} does not follow the piece before it");
        self.end += bytes.len();
        self.pieces.push((name, at, bytes));
    }

    /// Zero bytes up to `to`.
    fn pad(&mut self, to: usize) {
        self.add(self.end, "padding", vec![0; to - self.end]);
    }

    fn check(&self, file: &[u8]) {
        for (name, at, bytes) in &self.pieces {
            let found = file.get(*at..at + bytes.len());
            assert_eq!(
                found,
                Some(bytes.as_slice()),
                "{name} at file offset {at:#x}"
            );
        }
        assert_eq!(file.len(), self.end);
    }
}

fn dwords(values: &[u32]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

fn words(values: &[u16]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

/// An address in the code section.
fn text(offset: u32) -> u32 {
    TEXT + offset
}

/// The DOS program, which says that the file needs Windows, and the address of
/// the program header at 0x3C.
fn dos_program() -> Vec<u8> {
    let mut bytes = words(&[
        0x5A4D, 0x90, 3, 0, 4, 0, 0xFFFF, 0, 0xB8, 0, 0, 0, 0x40, 0, 0, 0,
    ]);
    bytes.resize(0x3C, 0);
    bytes.extend(dwords(&[0xB0]));
    bytes.extend([
        0x0E, 0x1F, 0xBA, 0x0E, 0, 0xB4, 0x09, 0xCD, 0x21, 0xB8, 0x01, 0x4C, 0xCD, 0x21,
    ]);
    bytes.extend(b"This program cannot be run in DOS mode.\r\r\n$");
    bytes.resize(0x80, 0);
    bytes
}

/// The record of the tools that made the objects: one object from one tool,
/// every word but the closing mark's combined with the checksum.
fn tool_record() -> Vec<u8> {
    const KEY: u32 = 0x8869_808D;
    let mut bytes = dwords(&[
        u32::from_le_bytes(*b"DanS") ^ KEY,
        KEY,
        KEY,
        KEY,
        0x000D_2636 ^ KEY,
        1 ^ KEY,
        u32::from_le_bytes(*b"Rich"),
        KEY,
    ]);
    bytes.resize(0x30, 0);
    bytes
}

fn section_header(name: &str, size: u32, address: u32, raw: u32, at: u32, flags: u32) -> Vec<u8> {
    let mut bytes = name.as_bytes().to_vec();
    bytes.resize(8, 0);
    bytes.extend(dwords(&[size, address, raw, at, 0, 0, 0, flags]));
    bytes
}

fn headers(file: &mut Pieces) {
    file.add(0, "DOS program", dos_program());
    file.add(0x80, "tool record", tool_record());
    let mut header = b"PE\0\0".to_vec();
    header.extend(words(&[0x14C, 3]));
    header.extend(dwords(&[TIMESTAMP, 0, 0]));
    header.extend(words(&[0xE0, 0x10F]));
    file.add(0xB0, "file header", header);

    let mut optional = words(&[0x10B, 6]);
    // Sizes of code and data, entry point, bases of code and data.
    optional.extend(dwords(&[0x1000, 0x2000, 0, 0x1024, 0x1000, 0x2000]));
    optional.extend(dwords(&[0x40_0000, 0x1000, 0x1000]));
    // System, image and subsystem versions.
    optional.extend(words(&[4, 0, 1, 0, 4, 0]));
    optional.extend(dwords(&[0, 0x4000, 0x1000, 0]));
    // A windowed program.
    optional.extend(words(&[2, 0]));
    optional.extend(dwords(&[0x10_0000, 0x1000, 0x10_0000, 0x1000, 0, 16]));
    file.add(0xC8, "optional header", optional);
    let mut directories = [(0, 0); 16];
    directories[1] = (0x14B4, 0x28);
    directories[2] = (RESOURCES, 0x310);
    directories[12] = (0x1000, 0x10);
    let directories: Vec<u32> = directories.iter().flat_map(|&(a, s)| [a, s]).collect();
    file.add(0x128, "data directories", dwords(&directories));
    file.add(
        0x1A8,
        ".text header",
        section_header(".text", 0x524, 0x1000, 0x1000, 0x1000, 0x6000_0020),
    );
    file.add(
        0x1D0,
        ".data header",
        section_header(".data", 0x2C4, 0x2000, 0, 0, 0xC000_0040),
    );
    file.add(
        0x1F8,
        ".rsrc header",
        section_header(".rsrc", 0x310, RESOURCES, 0x1000, 0x2000, 0x4000_0040),
    );
    file.pad(0x1000);
}

/// The registration data: the offsets of the project name and of the help
/// file's directory, the type library's identifier, then its flags, major and
/// minor version, followed by the two strings.
fn registration() -> Vec<u8> {
    let mut bytes = dwords(&[0, 0x30, 0x40, 0]);
    bytes.extend([0x5A; 16]);
    bytes.extend(words(&[0, 0, 0, 1, 0, 0, 0, 0]));
    bytes.extend(b"Project1\0\0\0\0\0\0\0\0\0");
    // Up to the next multiple of four.
    bytes.resize(0x44, 0);
    bytes
}

/// The import slots, the thunks, the start of the program and what the module
/// compiles to before the program header.
fn start_and_module(piece: &mut impl FnMut(u32, &'static str, Vec<u8>)) {
    // Names of the two functions, then an ordinal, then the end of the list.
    piece(
        0x000,
        "import slots",
        dwords(&[0x14FA, 0x1510, 0x8000_0064, 0]),
    );
    for (at, slot) in [(0x10, 0x00), (0x16, 0x04), (0x1C, 0x08)] {
        piece(
            at,
            "thunk",
            [vec![0xFF, 0x25], dwords(&[text(slot)])].concat(),
        );
    }
    piece(0x022, "alignment", vec![0; 2]);
    // Push the program header's address and call the thunk of ordinal 100.
    let mut start = vec![0x68];
    start.extend(dwords(&[text(0xBC)]));
    start.push(0xE8);
    start.extend(dwords(&[0x1C_u32.wrapping_sub(0x2E)]));
    piece(0x024, "entry code", start);
    piece(0x02E, "alignment", vec![0; 2]);

    piece(0x030, "registration data", registration());

    // Object information: index, object table, no private object, descriptor,
    // storage, one method and its table, no constants and their table.
    let mut information = words(&[1, 0]);
    information.extend(dwords(&[
        text(0x150),
        0,
        u32::MAX,
        u32::MAX,
        0,
        text(0x1A4),
        DATA,
    ]));
    information.extend(dwords(&[1]));
    information.extend(dwords(&[text(0xAC), 0]));
    information.extend(dwords(&[0, 0, text(0xAC)]));
    piece(0x074, "object information", information);
    piece(0x0AC, "method table", dwords(&[text(0x468)]));
    let mut stub = vec![0xBA];
    stub.extend(dwords(&[text(0x468)]));
    stub.push(0xB9);
    stub.extend(dwords(&[text(0x16)]));
    stub.extend([0xFF, 0xE1]);
    piece(0x0B0, "stub of Sub Main", stub);
}

fn program_header(piece: &mut impl FnMut(u32, &'static str, Vec<u8>)) {
    let mut header = b"VB5!".to_vec();
    header.extend(words(&[0x2636]));
    header.extend(b"VB6ENU.DLL\0\0\0\0");
    header.extend(b"*\0\0\0\0\0\0\0\0\0\0\0\0\0");
    header.extend(words(&[10]));
    // Both locales, Sub Main's stub, the project information.
    header.extend(dwords(&[0x409, 0x409, text(0xB0), text(0x1F4)]));
    // Built-in classes: the ones every program uses, the rest of the mask set.
    header.extend(dwords(&[0x0030_F000, 0xFFFF_FF00]));
    // Single threaded; one thread; no designed modules, components or slots.
    header.extend(dwords(&[8, 1]));
    header.extend(words(&[0, 0, 0, 0]));
    // The empty tables of designed modules and components; the registration data.
    header.extend(dwords(&[text(0x74), text(0x74), text(0x30)]));
    // Offsets of the base name, title, help file and project name.
    header.extend(dwords(&[0x78, 0x81, 0x8A, 0x8B]));
    header.extend([0; 16]);
    assert_eq!(header.len(), 0x78);
    piece(0x0BC, "program header", header);
    piece(0x134, "names", b"Project1\0Project1\0\0Project1\0".to_vec());
}

fn object_table(piece: &mut impl FnMut(u32, &'static str, Vec<u8>)) {
    // Storage of the project's objects, the project information, the scratch area.
    let mut table = dwords(&[0, DATA + 0x20, text(0x434), u32::MAX, 0, DATA + 0x10]);
    // No identifier, flagged as having one; one object.
    table.extend([0; 16]);
    table.extend(words(&[8, 1, 1, 0]));
    table.extend(dwords(&[text(0x1A4), 0, 0, 0, text(0x1DC)]));
    table.extend(dwords(&[0x409, 0x409, 0, 2]));
    assert_eq!(table.len(), 0x54);
    piece(0x150, "object table", table);
    // Object information, data description, storage, name, one method and no
    // list of names, the code page, a standard module.
    let descriptor = dwords(&[
        text(0x74),
        u32::MAX,
        text(0x1E8),
        0,
        DATA + 8,
        0,
        text(0x1D4),
        1,
        0,
        1252,
        0x1_8001,
        0,
    ]);
    piece(0x1A4, "module descriptor", descriptor);
    piece(0x1D4, "module name", b"Module1\0".to_vec());
    piece(0x1DC, "project name", b"Project1\0\0\0\0".to_vec());
    piece(
        0x1E8,
        "data description",
        [words(&[12, 8]), vec![0; 8]].concat(),
    );
}

fn project_records(piece: &mut impl FnMut(u32, &'static str, Vec<u8>)) {
    let mut root = vec![0; 0x23C];
    for (at, value) in [
        (0x00, 500),
        (0x04, text(0x150)),
        // The code's bounds, and the size and start of the uninitialised data.
        (0x0C, text(0x4A0)),
        (0x10, text(0x4B0)),
        (0x14, 0x2C4),
        (0x18, DATA),
        // The exception handler's thunk and the empty table of external functions.
        (0x1C, text(0x10)),
        (0x234, text(0x74)),
    ] {
        root[at..at + 4].copy_from_slice(&dwords(&[value]));
    }
    piece(0x1F4, "root record", root);
    piece(0x430, "module pointer table", dwords(&[u32::MAX]));
    let information = dwords(&[
        0,
        text(0x150),
        u32::MAX,
        0,
        text(0x430),
        0,
        0,
        0,
        u32::MAX,
        0,
    ]);
    piece(0x434, "project information", information);
}

fn procedure_and_imports(piece: &mut impl FnMut(u32, &'static str, Vec<u8>)) {
    // Push the constant 5, store it in the local at -0x88, leave.
    piece(
        0x45C,
        "p-code",
        vec![0xF5, 5, 0, 0, 0, 0x71, 0x78, 0xFF, 0x14],
    );
    piece(0x465, "alignment", vec![0; 3]);
    let mut descriptor = dwords(&[text(0x74)]);
    // Argument bytes, frame bytes, code bytes, descriptor size, no release tables.
    descriptor.extend(words(&[4, 4, 12, 0x24, 0, 0, 0, 0]));
    piece(0x468, "procedure descriptor", descriptor);
    piece(0x47C, "descriptor end", vec![0; 4]);
    piece(0x480, "first release table", dwords(&[12, 0, 0]));
    piece(0x48C, "second release table", dwords(&[12, 0, 0]));
    piece(0x498, "filler", vec![0xCC; 8]);
    piece(0x4A0, "start of code", vec![0xE9; 4]);
    piece(0x4A4, "filler", vec![0xCC; 12]);
    piece(0x4B0, "end of code", vec![0x9E; 4]);
    // One library: its lookup list, name and import slots; then the empty entry.
    piece(
        0x4B4,
        "import descriptor",
        dwords(&[0x14DC, 0, 0, 0x14EC, 0x1000]),
    );
    piece(0x4C8, "last import descriptor", vec![0; 20]);
    piece(
        0x4DC,
        "lookup list",
        dwords(&[0x14FA, 0x1510, 0x8000_0064, 0]),
    );
    piece(0x4EC, "library name", b"MSVBVM60.DLL\0\0".to_vec());
    piece(
        0x4FA,
        "exception handler name",
        b"\0\0__vbaExceptHandler\0\0".to_vec(),
    );
    piece(0x510, "engine name", b"\0\0ProcCallEngine\0\0".to_vec());
}

/// One block of a version resource: its size, the size and type of its value,
/// its key, its value and its children, each part at a multiple of four bytes.
fn block(key: &str, value_length: u16, kind: u16, value: &[u8], children: &[Vec<u8>]) -> Vec<u8> {
    let mut bytes = words(&[0, value_length, kind]);
    bytes.extend(utf16(&format!("{key}\0")));
    bytes.resize(bytes.len().next_multiple_of(4), 0);
    bytes.extend_from_slice(value);
    for child in children {
        bytes.resize(bytes.len().next_multiple_of(4), 0);
        bytes.extend_from_slice(child);
    }
    bytes.resize(bytes.len().next_multiple_of(4), 0);
    let length = u16::try_from(bytes.len()).unwrap();
    bytes[..2].copy_from_slice(&length.to_le_bytes());
    bytes
}

/// A named string; the value's length is given in bytes.
fn string(key: &str, value: &str) -> Vec<u8> {
    let value = utf16(&format!("{value}\0"));
    block(key, value.len() as u16, 1, &value, &[])
}

fn version() -> Vec<u8> {
    // Signature, structure version, file and product versions 1.0.0.0, no flags,
    // 32-bit Windows, an application, no date.
    let fixed = dwords(&[
        0xFEEF_04BD,
        0x1_0000,
        0x1_0000,
        0,
        0x1_0000,
        0,
        0,
        0,
        4,
        1,
        0,
        0,
        0,
    ]);
    let translation = block("Translation", 4, 0, &words(&[0x409, 1200]), &[]);
    let strings = [
        string("ProductName", "Project1"),
        string("FileVersion", "1.00"),
        string("ProductVersion", "1.00"),
        string("InternalName", "Project1"),
        string("OriginalFilename", "Project1.exe"),
    ];
    let table = block("040904B0", 0, 1, &[], &strings);
    block(
        "VS_VERSION_INFO",
        52,
        0,
        &fixed,
        &[
            block("VarFileInfo", 0, 0, &[], &[translation]),
            block("StringFileInfo", 0, 1, &[], &[table]),
        ],
    )
}

/// A resource directory with one level's numbered entries.
fn directory(entries: &[(u32, u32)]) -> Vec<u8> {
    let mut bytes = dwords(&[0, TIMESTAMP, 0]);
    bytes.extend(words(&[0, entries.len() as u16]));
    for &(id, offset) in entries {
        bytes.extend(dwords(&[id, offset]));
    }
    bytes
}

fn resources(file: &mut Pieces) {
    const DIRECTORY: u32 = 0x8000_0000;
    let mut piece = |at: usize, name, bytes| file.add(0x2000 + at, name, bytes);
    // Icon images (3), icon groups (14) and the version (16).
    let types = [
        (3, DIRECTORY | 0x58),
        (14, DIRECTORY | 0x40),
        (16, DIRECTORY | 0x28),
    ];
    piece(0x000, "types", directory(&types));
    piece(0x028, "versions", directory(&[(1, DIRECTORY | 0x70)]));
    piece(0x040, "icon groups", directory(&[(1, DIRECTORY | 0x88)]));
    piece(0x058, "icons", directory(&[(30001, DIRECTORY | 0xA0)]));
    piece(0x070, "version's language", directory(&[(0x409, 0xB8)]));
    piece(0x088, "group's language", directory(&[(0, 0xC8)]));
    piece(0x0A0, "icon's language", directory(&[(0, 0xD8)]));
    // Address, size and code page of each resource's bytes.
    piece(
        0x0B8,
        "version entry",
        dwords(&[RESOURCES + 0xF0, 0x1E4, 1200, 0]),
    );
    piece(
        0x0C8,
        "group entry",
        dwords(&[RESOURCES + 0x2D4, 20, 1200, 0]),
    );
    piece(
        0x0D8,
        "icon entry",
        dwords(&[RESOURCES + 0x2E8, 40, 1200, 0]),
    );
    piece(0x0E8, "alignment", vec![0; 8]);
    piece(0x0F0, "version", version());
    // One 16 by 16 image, 40 bytes long, stored as icon 30001.
    let mut group = words(&[0, 1, 1]);
    group.extend([16, 16, 0, 0]);
    // Planes and bits per pixel are those of the image's own header.
    group.extend(&ICON_IMAGE[12..16]);
    group.extend(dwords(&[40]));
    group.extend(words(&[30001]));
    piece(0x2D4, "icon group", group);
    piece(0x2E8, "icon image", ICON_IMAGE.to_vec());
    file.pad(0x3000);
}

#[test]
fn a_one_module_program_has_no_unexplained_byte() {
    let folder = Folder::new("every_byte");
    folder.write("Project1.vbp", PROJECT);
    folder.write("Module1.bas", MODULE);
    let program = std::fs::read(build(&folder.input("Project1.vbp")).unwrap()).unwrap();

    let mut file = Pieces::default();
    headers(&mut file);
    let mut piece = |at: u32, name, bytes| file.add(0x1000 + at as usize, name, bytes);
    start_and_module(&mut piece);
    program_header(&mut piece);
    object_table(&mut piece);
    project_records(&mut piece);
    procedure_and_imports(&mut piece);
    file.pad(0x2000);
    resources(&mut file);
    file.check(&program);
}
