//! Where `Static` locals live and how they are described.

mod common;

use common::*;
use vb6_compile::{CompileError, Unsupported};

fn compiled(text: &str) -> Object {
    let source = parse("Module1", text);
    read(&compile(project(vec![source.module()])).unwrap())
}

#[test]
fn static_locals_have_their_own_storage_and_description() {
    let object = compiled(
        "Dim m As Long\n\
         Sub S()\n    Static s As String\n    Static n As Long\n    n = 1\n    s = \"a\"\nEnd Sub\n",
    );

    let text = object.section(".text");
    let empty_tables = "0c 00 00 00 00 00 00 00 00 00 00 00";
    let expected = joined(&[
        (0x000, hex("ff 25 00 00 00 00 | ff 25 00 00 00 00 | c3 00 00 00")),
        // Object information: one slot, one constant.
        (0x010, hex("01 00 00 00  00 00 00 00  00 00 00 00  ff ff ff ff")),
        (0x020, hex("ff ff ff ff  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x030, hex("01 00 00 00  00 00 00 00  01 00 20 00  00 00 00 00")),
        (0x040, hex("00 00 00 00  00 00 00 00")),
        // The constant (the text "a"), the method table and the stub of S.
        (0x048, hex("00 00 00 00  00 00 00 00")),
        (0x050, hex("ba 00 00 00 00 b9 00 00 00 00 ff e1")),
        // Object table of one object.
        (0x05C, hex("00 00 00 00  00 00 00 00  00 00 00 00  ff ff ff ff")),
        (0x06C, vec![0; 0x10]),
        (0x07C, hex("00 00 00 00  00 00 00 00  08 00 01 00  01 00 00 00")),
        (0x08C, vec![0; 0x10]),
        (0x09C, hex("00 00 00 00  09 04 00 00  09 04 00 00  00 00 00 00")),
        (0x0AC, hex("02 00 00 00")),
        // Its descriptor: the information, the two descriptions, the two blocks of storage,
        // the name, no methods, the code page and the flags.
        (0x0B0, hex("00 00 00 00  ff ff ff ff  00 00 00 00  00 00 00 00")),
        (0x0C0, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x0D0, hex("00 00 00 00  e4 04 00 00  01 80 01 00  00 00 00 00")),
        (0x0E0, b"Module1\0Project1\0\0\0\0".to_vec()),
        // The module's data: nothing to release.
        (0x0F4, hex("0c 00 08 00  00 00 00 00  00 00 00 00")),
        // The literal.
        (0x100, hex("02 00 00 00  61 00 00 00")),
        // The data of the `Static` locals: 8 bytes, of which the text at 0 is released.
        (0x108, hex("10 00 08 00  00 00 01 00  00 00 00 00  00 00 01 00")),
        (0x118, hex("f4 01 00 00")),
        (0x11C, vec![0; 0x10]),
        (0x12C, hex("cc 02 00 00")),
        (0x130, vec![0; 0x224]),
        // The project information.
        (0x354, hex("ff ff ff ff  00 00 00 00")),
        (0x35C, hex("00 00 00 00  ff ff ff ff  00 00 00 00  00 00 00 00")),
        (0x36C, hex("00 00 00 00  00 00 00 00  00 00 00 00  ff ff ff ff  00 00 00 00")),
    ]);
    assert_eq!(text.data.len(), 0x3CC);
    assert_eq!(text.data[..0x380], expected[..]);
    // S (1 into the second static, the text into the first), its descriptor and empty tables.
    let procedure = joined(&[
        (0x00, hex("f5 01 00 00 00 | 5f 08 00 04 00 8f 04 00")),
        (0x0D, hex("1b 00 00 | 5f 08 00 04 00 fd 91 00 00 | 14 00 00")),
        (0x1C, hex("00 00 00 00  04 00  00 00  1c 00  24 00  00 00  00 00  00 00  00 00")),
        (0x30, hex("00 00 00 00")),
        (0x34, hex(empty_tables)),
        (0x40, hex(empty_tables)),
    ]);
    assert_eq!(text.data[0x380..], procedure[..]);
    assert_eq!(
        relocations(text),
        [
            (0x002, ".idata$5+0x0"),
            (0x008, ".idata$5+0x4"),
            (0x014, ".text+0x5c"),
            (0x028, ".text+0xb0"),
            (0x02C, ".bss+0x0"),
            (0x034, ".text+0x4c"),
            (0x044, ".text+0x48"),
            (0x048, ".text+0x104"),
            (0x04C, ".text+0x39c"),
            (0x051, ".text+0x39c"),
            (0x056, ".text+0x6"),
            (0x060, ".bss+0x28"),
            (0x064, ".text+0x358"),
            (0x070, ".bss+0x18"),
            (0x08C, ".text+0xb0"),
            (0x09C, ".text+0xe8"),
            (0x0B0, ".text+0x10"),
            (0x0B8, ".text+0xf4"),
            (0x0BC, ".text+0x108"),
            // The module's data follows the module's own 8 bytes, the statics follow it.
            (0x0C0, ".bss+0x8"),
            (0x0C4, ".bss+0x10"),
            (0x0C8, ".text+0xe0"),
            (0x11C, ".text+0x5c"),
            (0x124, "VB@BTXT"),
            (0x128, "VB@ETXT"),
            (0x130, ".bss+0x0"),
            (0x134, ".text+0x0"),
            (0x34C, ".text+0x10"),
            (0x35C, ".text+0x5c"),
            (0x368, ".text+0x354"),
            (0x39C, ".text+0x10"),
        ]
    );
    assert_eq!(object.section(".bss").size, 716);
}

#[test]
fn static_locals_are_released_by_their_places_in_the_static_data() {
    let object = compiled(
        "Sub S()\n    Static o As Object\n    Static b As Byte\n    Static d As Double\n    \
         Static x\nEnd Sub\n",
    );
    // 32 bytes: the object at 0 and the variant at 16 are released, the numbers are not.
    let expected = hex("14 00 20 00 00 00 02 00 00 00 00 00 | 00 00 03 00 10 00 02 00");
    let text = &object.section(".text").data;
    assert_eq!(text[0xFC..0x110], expected[..]);
}

#[test]
fn a_modules_static_locals_are_stored_before_the_next_module() {
    let first = parse("Module1", "Dim a As Long\nSub S()\n    Static n As Long\n    n = 1\nEnd Sub\n");
    let second =
        parse("Module2", "Dim b As Long\nSub T()\n    Static k As Long\n    k = 2\nEnd Sub\n");

    let object = read(&compile(project(vec![first.module(), second.module()])).unwrap());

    let text = object.section(".text");
    let storage: Vec<&str> = relocations(text)
        .into_iter()
        .map(|(_, target)| target)
        .filter(|target| target.starts_with(".bss"))
        .collect();
    // Each module: its own 8 bytes, 8 of data, then 4 for its `Static` local, before the next
    // module's. The object table's two blocks come last.
    let expected = [
        ".bss+0x0",  // Module1's object information
        ".bss+0x14", // Module2's object information
        ".bss+0x38", // the object table
        ".bss+0x28",
        ".bss+0x8", // Module1's data and `Static` data
        ".bss+0x10",
        ".bss+0x1c", // Module2's
        ".bss+0x24",
        ".bss+0x0", // the root record
    ];
    assert_eq!(storage, expected);
    assert_eq!(object.section(".bss").size, 816);
}

#[test]
fn an_enum_of_a_later_module_named_by_a_declaration() {
    let shared = "Public Enum E\n    One\nEnd Enum\n";
    for text in [
        "Dim v As E\n",
        "Sub S()\n    Dim v As E\nEnd Sub\n",
        "Sub S(v As E)\nEnd Sub\n",
        "Function F() As Module2.E\nEnd Function\n",
    ] {
        let first = parse("Module1", text);
        let second = parse("Module2", shared);
        let refused = compile(project(vec![first.module(), second.module()]));
        let Err(CompileError::Unsupported(part)) = refused else { panic!("{text}: {refused:?}") };
        assert_eq!(part, Unsupported::ModuleOrder { module: "Module1".to_owned() }, "{text}");

    }
}
