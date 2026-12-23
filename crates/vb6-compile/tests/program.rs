//! Standard modules from source text to the object file.

mod common;

use common::*;
use vb6_compile::compile_project;
use vb6_object::{ObjectBuilder, SectionId};

const ONE_MODULE: &str = "Dim total As Long
Dim text As String

Sub Main()
    Dim n As Long
    Dim s As String
    n = 5
    total = n
    s = \"hi\"
    Second
End Sub

Sub Second()
End Sub
";

#[test]
fn one_module_byte_for_byte() {
    let source = parse("Module1", ONE_MODULE);
    let module = source.module();
    let object = read(&compile(project(vec![module])).unwrap());

    let names: Vec<&str> = object.sections.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(
        names,
        [
            ".debug$S", ".text", ".text$0", ".text$2", ".rsrc$01", ".rsrc$02", ".idata$2",
            ".idata$3", ".idata$4", ".idata$5", ".idata$6", ".drectve", ".bss"
        ]
    );

    let text = object.section(".text");
    let expected = joined(&[
        // The two import thunks, and the start-up section of the program step.
        (0x000, hex("ff 25 00 00 00 00 | ff 25 00 00 00 00 | c3 00 00 00")),
        // Object information: index 0, no private object, two slots, two constants of 32.
        (0x010, hex("01 00 00 00  00 00 00 00  00 00 00 00  ff ff ff ff")),
        (0x020, hex("ff ff ff ff  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x030, hex("02 00 00 00  00 00 00 00  02 00 20 00  00 00 00 00")),
        (0x040, hex("00 00 00 00  00 00 00 00")),
        // Its constant table and method table.
        (0x048, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
        // The stubs of Main and Second.
        (0x058, hex("ba 00 00 00 00 b9 00 00 00 00 ff e1")),
        (0x064, hex("ba 00 00 00 00 b9 00 00 00 00 ff e1")),
        // Object table: one object, the project's language, version 2.
        (0x070, hex("00 00 00 00  00 00 00 00  00 00 00 00  ff ff ff ff")),
        (0x080, vec![0; 0x10]),
        (0x090, hex("00 00 00 00  00 00 00 00  08 00 01 00  01 00 00 00")),
        (0x0A0, vec![0; 0x10]),
        (0x0B0, hex("00 00 00 00  09 04 00 00  09 04 00 00  00 00 00 00")),
        (0x0C0, hex("02 00 00 00")),
        // The module's descriptor: no methods, code page 1252, standard module.
        (0x0C4, hex("00 00 00 00  ff ff ff ff  00 00 00 00  00 00 00 00")),
        (0x0D4, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x0E4, hex("00 00 00 00  e4 04 00 00  01 80 01 00  00 00 00 00")),
        (0x0F4, b"Module1\0".to_vec()),
        (0x0FC, b"Project1\0\0\0\0".to_vec()),
        // The module's data: 12 bytes, the string variable at 4 is released.
        (0x108, hex("10 00 0c 00  00 00 01 00  00 00 00 00  04 00 01 00")),
        (0x118, hex("04 00 00 00  68 00 69 00  00 00 00 00")),
        // The root record.
        (0x124, hex("f4 01 00 00")),
        (0x128, vec![0; 0x10]),
        // The size of all uninitialised storage.
        (0x138, hex("c8 02 00 00")),
        (0x13C, vec![0; 0x224]),
        // The module pointer table and the project information.
        (0x360, hex("ff ff ff ff")),
        (0x364, hex("00 00 00 00  00 00 00 00  ff ff ff ff  00 00 00 00")),
        (0x374, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x384, hex("ff ff ff ff  00 00 00 00")),
        // Second: ExitProc, then its descriptor and two empty release tables.
        (0x38C, hex("14 00 00 00")),
        (0x390, hex("00 00 00 00  04 00  00 00  04 00  24 00  00 00  00 00  00 00  00 00")),
        (0x3A4, hex("00 00 00 00")),
        (0x3A8, hex("0c 00 00 00 00 00 00 00 00 00 00 00")),
        (0x3B4, hex("0c 00 00 00 00 00 00 00 00 00 00 00")),
        // Main: n = 5, total = n, s = constant 0, call constant 1, ExitProc.
        (0x3C0, hex("f5 05 00 00 00 | 71 78 ff | 6c 78 ff | 99 08 00 00 00")),
        (0x3D0, hex("1b 00 00 | 43 74 ff | 0a 01 00 00 00 | 14")),
        (0x3DC, hex("00 00 00 00  04 00  08 00  1c 00  28 00  00 00  00 00  00 00  00 00")),
        (0x3F0, hex("00 00 00 00")),
        // The frame releases the string local at -0x8C.
        (0x3F4, hex("10 00 00 00 00 00 01 00 00 00 00 00 | 74 ff 01 00")),
        (0x404, hex("0c 00 00 00 00 00 00 00 00 00 00 00")),
    ]);
    assert_eq!(text.data, expected);
    assert_eq!(
        relocations(text),
        [
            (0x002, ".idata$5+0x0"),
            (0x008, ".idata$5+0x4"),
            // Object information: object table, descriptor, storage, methods, constants.
            (0x014, ".text+0x70"),
            (0x028, ".text+0xc4"),
            (0x02C, ".bss+0x0"),
            (0x034, ".text+0x50"),
            (0x044, ".text+0x48"),
            // Constant 0 is the string, constant 1 the stub of Second.
            (0x048, ".text+0x11c"),
            (0x04C, ".text+0x64"),
            // The method table points at the descriptors of Main and Second.
            (0x050, ".text+0x3dc"),
            (0x054, ".text+0x390"),
            // Each stub: its descriptor and the engine.
            (0x059, ".text+0x3dc"),
            (0x05E, ".text+0x6"),
            (0x065, ".text+0x390"),
            (0x06A, ".text+0x6"),
            // Object table: storage, project information, its own storage, entries, name.
            (0x074, ".bss+0x24"),
            (0x078, ".text+0x364"),
            (0x084, ".bss+0x14"),
            (0x0A0, ".text+0xc4"),
            (0x0B0, ".text+0xfc"),
            // Descriptor: object information, data description, storage, name.
            (0x0C4, ".text+0x10"),
            (0x0CC, ".text+0x108"),
            (0x0D4, ".bss+0x8"),
            (0x0DC, ".text+0xf4"),
            // Root record: object table, code bounds, storage, handler, externals.
            (0x128, ".text+0x70"),
            (0x130, "VB@BTXT"),
            (0x134, "VB@ETXT"),
            (0x13C, ".bss+0x0"),
            (0x140, ".text+0x0"),
            (0x358, ".text+0x10"),
            // Project information: object table and module pointers.
            (0x368, ".text+0x70"),
            (0x374, ".text+0x360"),
            // Each descriptor's object information.
            (0x390, ".text+0x10"),
            (0x3DC, ".text+0x10"),
        ]
    );

    // 0x14 bytes for the module, then 0x10 and 0x2A4 for the object table.
    assert_eq!(object.section(".bss").size, 0x2C8);
    assert_eq!(
        object.section(".idata$6").data,
        joined(&[
            (0x00, b"MSVBVM60.DLL\0\0\0\0".to_vec()),
            (0x10, b"__vbaExceptHandler\0\0\0\0".to_vec()),
            (0x26, b"ProcCallEngine\0\0\0\0".to_vec()),
        ])
    );
    let named: Vec<(&str, &str, u32)> = object
        .symbols
        .iter()
        .filter(|(name, ..)| !name.starts_with("___vba@@"))
        .map(|(name, section, value)| (name.as_str(), section.as_str(), *value))
        .collect();
    assert_eq!(
        named,
        [
            ("___vbaS", ".text", 0x0C),
            ("VB@TEXT", ".text", 0),
            ("VB@BTXT", ".text$0", 0),
            ("VB@ETXT", ".text$2", 0),
            ("VB@BSS", ".bss", 0),
            ("_Module1", ".bss", 8),
            ("?Second@Module1@@AAGXXZ", ".text", 0x64),
            ("VB@BTXT", "undefined", 0),
            ("VB@ETXT", "undefined", 0),
            ("?Main@Module1@@AAGXXZ", ".text", 0x58),
        ]
    );
}

#[test]
fn two_modules_share_a_string() {
    let first = parse("Module1", "Sub Main()\n    Dim s As String\n    s = \"hi\"\nEnd Sub\n");
    let second = parse(
        "Module2",
        "Sub Other()\n    Dim s As String\n    s = \"hi\"\n    Last\nEnd Sub\n\nSub Last()\nEnd Sub\n",
    );
    let one = first.module();
    let two = second.module();
    let object = read(&compile(project(vec![one, two])).unwrap());

    let text = object.section(".text");
    let empty_tables = "0c 00 00 00 00 00 00 00 00 00 00 00";
    let text_local = "10 00 00 00 00 00 01 00 00 00 00 00 | 78 ff 01 00";
    let expected = joined(&[
        (0x000, hex("ff 25 00 00 00 00 | ff 25 00 00 00 00 | c3 00 00 00")),
        // Module1: one slot, one constant; its table, method table and stub.
        (0x010, hex("01 00 00 00  00 00 00 00  00 00 00 00  ff ff ff ff")),
        (0x020, hex("ff ff ff ff  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x030, hex("01 00 00 00  00 00 00 00  01 00 20 00  00 00 00 00")),
        (0x040, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x050, hex("ba 00 00 00 00 b9 00 00 00 00 ff e1")),
        // Module2: index 1, two slots, two constants; its tables and stubs.
        (0x05C, hex("01 00 01 00  00 00 00 00  00 00 00 00  ff ff ff ff")),
        (0x06C, hex("ff ff ff ff  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x07C, hex("02 00 00 00  00 00 00 00  02 00 20 00  00 00 00 00")),
        (0x08C, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x09C, hex("00 00 00 00  00 00 00 00")),
        (0x0A4, hex("ba 00 00 00 00 b9 00 00 00 00 ff e1")),
        (0x0B0, hex("ba 00 00 00 00 b9 00 00 00 00 ff e1")),
        // Object table of two objects.
        (0x0BC, hex("00 00 00 00  00 00 00 00  00 00 00 00  ff ff ff ff")),
        (0x0CC, vec![0; 0x10]),
        (0x0DC, hex("00 00 00 00  00 00 00 00  08 00 02 00  02 00 00 00")),
        (0x0EC, vec![0; 0x10]),
        (0x0FC, hex("00 00 00 00  09 04 00 00  09 04 00 00  00 00 00 00")),
        (0x10C, hex("02 00 00 00")),
        (0x110, hex("00 00 00 00  ff ff ff ff  00 00 00 00  00 00 00 00")),
        (0x120, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x130, hex("00 00 00 00  e4 04 00 00  01 80 01 00  00 00 00 00")),
        (0x140, hex("00 00 00 00  ff ff ff ff  00 00 00 00  00 00 00 00")),
        (0x150, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x160, hex("00 00 00 00  e4 04 00 00  01 80 01 00  00 00 00 00")),
        (0x170, b"Module1\0Module2\0Project1\0\0\0\0".to_vec()),
        // One record for the equal data of the modules, and one for the literal both use.
        (0x18C, hex("0c 00 08 00  00 00 00 00  00 00 00 00")),
        (0x198, hex("04 00 00 00  68 00 69 00  00 00 00 00")),
        (0x1A4, hex("f4 01 00 00")),
        (0x1A8, vec![0; 0x10]),
        (0x1B8, hex("28 03 00 00")),
        (0x1BC, vec![0; 0x224]),
        (0x3E0, hex("ff ff ff ff  ff ff ff ff")),
        (0x3E8, hex("00 00 00 00  00 00 00 00  ff ff ff ff  00 00 00 00")),
        (0x3F8, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x408, hex("ff ff ff ff  00 00 00 00")),
        // Last.
        (0x410, hex("14 00 00 00")),
        (0x414, hex("00 00 00 00  04 00  00 00  04 00  24 00  00 00  00 00  00 00  00 00")),
        (0x428, hex("00 00 00 00")),
        (0x42C, hex(empty_tables)),
        (0x438, hex(empty_tables)),
        // Main.
        (0x444, hex("1b 00 00 | 43 78 ff | 14 00")),
        (0x44C, hex("00 00 00 00  04 00  04 00  08 00  28 00  00 00  00 00  00 00  00 00")),
        (0x460, hex("00 00 00 00")),
        (0x464, hex(text_local)),
        (0x474, hex(empty_tables)),
        // Other.
        (0x480, hex("1b 00 00 | 43 78 ff | 0a 01 00 00 00 | 14")),
        (0x48C, hex("00 00 00 00  04 00  04 00  0c 00  28 00  00 00  00 00  00 00  00 00")),
        (0x4A0, hex("00 00 00 00")),
        (0x4A4, hex(text_local)),
        (0x4B4, hex(empty_tables)),
    ]);
    assert_eq!(text.data, expected);
    assert_eq!(
        relocations(text),
        [
            (0x002, ".idata$5+0x0"),
            (0x008, ".idata$5+0x4"),
            (0x014, ".text+0xbc"),
            (0x028, ".text+0x110"),
            (0x02C, ".bss+0x0"),
            (0x034, ".text+0x4c"),
            (0x044, ".text+0x48"),
            // Module1's string constant.
            (0x048, ".text+0x19c"),
            (0x04C, ".text+0x44c"),
            (0x051, ".text+0x44c"),
            (0x056, ".text+0x6"),
            (0x060, ".text+0xbc"),
            (0x074, ".text+0x140"),
            (0x078, ".bss+0x10"),
            (0x080, ".text+0x9c"),
            (0x090, ".text+0x94"),
            // Module2's constants: the same string, then the stub of Last.
            (0x094, ".text+0x19c"),
            (0x098, ".text+0xb0"),
            (0x09C, ".text+0x48c"),
            (0x0A0, ".text+0x414"),
            (0x0A5, ".text+0x48c"),
            (0x0AA, ".text+0x6"),
            (0x0B1, ".text+0x414"),
            (0x0B6, ".text+0x6"),
            (0x0C0, ".bss+0x30"),
            (0x0C4, ".text+0x3e8"),
            (0x0D0, ".bss+0x20"),
            (0x0EC, ".text+0x110"),
            (0x0FC, ".text+0x180"),
            // The two descriptors point at one data description.
            (0x110, ".text+0x10"),
            (0x118, ".text+0x18c"),
            (0x120, ".bss+0x8"),
            (0x128, ".text+0x170"),
            (0x140, ".text+0x5c"),
            (0x148, ".text+0x18c"),
            (0x150, ".bss+0x18"),
            (0x158, ".text+0x178"),
            (0x1A8, ".text+0xbc"),
            (0x1B0, "VB@BTXT"),
            (0x1B4, "VB@ETXT"),
            (0x1BC, ".bss+0x0"),
            (0x1C0, ".text+0x0"),
            (0x3D8, ".text+0x10"),
            (0x3EC, ".text+0xbc"),
            (0x3F8, ".text+0x3e0"),
            (0x414, ".text+0x5c"),
            (0x44C, ".text+0x10"),
            (0x48C, ".text+0x5c"),
        ]
    );
    assert_eq!(object.section(".bss").size, 0x328);
}

#[test]
fn the_data_description_keeps_declaration_order_when_the_layout_does_not() {
    // The public variable is laid out first; the description still lists the private one first.
    let source = parse(
        "Module1",
        "Private first As String\nPublic second As String\n\nSub Main()\nEnd Sub\n",
    );
    let module = source.module();
    let object = read(&compile(project(vec![module])).unwrap());

    let text = object.section(".text");
    let description = hex("14 00 0c 00  00 00 02 00  00 00 00 00  04 00 01 00  00 00 01 00");
    let found: Vec<usize> = text
        .data
        .windows(description.len())
        .enumerate()
        .filter(|(_, bytes)| *bytes == description)
        .map(|(at, _)| at)
        .collect();
    assert_eq!(found.len(), 1);
    // The module's descriptor points at it.
    let target = format!(".text+{:#x}", found[0]);
    assert_eq!(relocations(text).into_iter().filter(|(_, to)| *to == target).count(), 1);
}

/// Where `needle` occurs in `data`; it must occur exactly once.
fn only(data: &[u8], needle: &[u8]) -> usize {
    let found: Vec<usize> = data
        .windows(needle.len())
        .enumerate()
        .filter(|(_, bytes)| *bytes == needle)
        .map(|(at, _)| at)
        .collect();
    assert_eq!(found.len(), 1, "{needle:02x?} in {data:02x?}");
    found[0]
}

#[test]
fn strings_variants_and_objects_are_released() {
    let source = parse(
        "Module1",
        "Dim s As String\nDim v As Variant\nDim o As Object\n\n\
         Sub Main()\n    Dim a As String\n    Dim b As Variant\n    Dim c As Object\nEnd Sub\n",
    );
    let object = read(&compile(project(vec![source.module()])).unwrap());
    let text = object.section(".text");

    // The module's data: s at 0, v at 4, o at 0x14, then the closing slot. No entry has a
    // member number.
    let data = hex("18 00 1c 00  00 00 03 00  00 00 00 00  00 00 01 00  04 00 02 00  14 00 03 00");
    let data_at = only(&text.data, &data);
    // The frame's locals: a at -0x88, b (16 bytes) at -0x98, c at -0x9C.
    let frame = hex("18 00 00 00  00 00 03 00  00 00 00 00  78 ff 01 00  68 ff 02 00  64 ff 03 00");
    only(&text.data, &frame);

    let target = format!(".text+{data_at:#x}");
    assert_eq!(relocations(text).into_iter().filter(|(_, to)| *to == target).count(), 1);
}

#[test]
fn short_fixed_length_strings_are_stored_in_place_and_not_released() {
    let source = parse(
        "Module1",
        "Dim s As String * 64\nDim t As String\n\n\
         Sub Main()\n    Dim a As String * 64\n    Dim b As String\nEnd Sub\n",
    );
    let object = read(&compile(project(vec![source.module()])).unwrap());
    let text = object.section(".text");

    // s takes 128 bytes at 0, t is at 0x80, then the closing slot. Only t has an entry.
    only(&text.data, &hex("10 00 88 00  00 00 01 00  00 00 00 00  80 00 01 00"));
    // a takes 128 bytes, down to -0x104; b is below it, at -0x108, and alone has an entry.
    only(&text.data, &hex("10 00 00 00  00 00 01 00  00 00 00 00  f8 fe 01 00"));
}

#[test]
fn the_root_record_counts_the_storage_the_program_step_reserves() {
    let source = parse("Module1", ONE_MODULE);
    let reserving = |object: &mut ObjectBuilder, root: SectionId| {
        object.reserve_uninitialized(12);
        start(object, root)
    };
    let bytes = compile_project(project(vec![source.module()]), reserving, b"a.obj", 0x1234_5678).unwrap();
    let object = read(&bytes);

    assert_eq!(object.section(".bss").size, 0x2D4);
    let data = &object.section(".text").data;
    let record = only(data, &hex("f4 01 00 00"));
    assert_eq!(data[record + 0x14..record + 0x18], [0xD4, 0x02, 0, 0]);
}

/// The frame table of a procedure with a `String` local and then a `Variant` one, named by one
/// letter each, when the machine's locale is `locale`.
fn two_local_table(locale: u32) -> Vec<u8> {
    let source = parse_bytes(
        "Module1",
        b"Sub Main()\n    Dim \xE0 As String\n    Dim \xE6 As Variant\nEnd Sub\n",
    );
    let mut project = project(vec![source.module()]);
    project.facts.second_lcid = locale;
    let object = read(&compile(project).unwrap());
    let text = &object.section(".text").data;
    let header = hex("14 00 00 00 00 00 02 00 00 00 00 00");
    let at = text.windows(header.len()).position(|window| window == header);
    let at = at.expect("a table of two entries");
    text[at..at + 0x14].to_vec()
}

/// The locals are listed by the chain their names fall in under the machine's locale, not the
/// project's language.
#[test]
fn locals_are_listed_by_the_machines_locale() {
    let header = "14 00 00 00 00 00 02 00 00 00 00 00";
    assert_eq!(two_local_table(0x409), hex(&format!("{header} | 68 ff 02 00 | 78 ff 01 00")));
    assert_eq!(two_local_table(0x41F), hex(&format!("{header} | 78 ff 01 00 | 68 ff 02 00")));
}
