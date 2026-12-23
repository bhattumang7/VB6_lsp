//! Standard modules that use one another, from source text to the object file.

mod common;

use common::*;
use vb6_compile::CompileError;

const CALLER: &str = "Dim mine As Long

Sub Main()
    total = 5
    Helper
    mine = Module2.total
End Sub

Sub Back()
End Sub
";

const CALLED: &str = "Option Compare Text

Public first As Integer
Public total As Long

Sub Helper()
    Back
    total = 1
End Sub
";

#[test]
fn two_modules_call_each_other_and_share_a_variable() {
    let caller = parse("Module1", CALLER);
    let called = parse("Module2", CALLED);
    let object = read(&compile(project(vec![caller.module(), called.module()])).unwrap());

    let text = object.section(".text");
    let empty_tables = "0c 00 00 00 00 00 00 00 00 00 00 00";
    let expected = joined(&[
        (0x000, hex("ff 25 00 00 00 00 | ff 25 00 00 00 00 | c3 00 00 00")),
        // Module2's records come first: Module1's constants are the first thing that reaches
        // them. Object information: index 1, one slot, one constant.
        (0x010, hex("01 00 01 00  00 00 00 00  00 00 00 00  ff ff ff ff")),
        (0x020, hex("ff ff ff ff  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x030, hex("01 00 00 00  00 00 00 00  01 00 20 00  00 00 00 00")),
        (0x040, hex("00 00 00 00  00 00 00 00")),
        // Its constant (the stub of Back), its method table, and the stub of Helper.
        (0x048, hex("00 00 00 00  00 00 00 00")),
        (0x050, hex("ba 00 00 00 00 b9 00 00 00 00 ff e1")),
        // Module1: index 0, two slots, two constants.
        (0x05C, hex("01 00 00 00  00 00 00 00  00 00 00 00  ff ff ff ff")),
        (0x06C, hex("ff ff ff ff  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x07C, hex("02 00 00 00  00 00 00 00  02 00 20 00  00 00 00 00")),
        (0x08C, hex("00 00 00 00  00 00 00 00")),
        // Constants `total` and the stub of Helper, the method table, the stubs of Main and
        // Back.
        (0x094, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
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
        // Module2 compares text: 0x40 in its descriptor flags.
        (0x160, hex("00 00 00 00  e4 04 00 00  41 80 01 00  00 00 00 00")),
        (0x170, b"Module1\0Module2\0Project1\0\0\0\0".to_vec()),
        // The data of the two modules: 4 and 8 bytes, nothing to release.
        (0x18C, hex("0c 00 08 00  00 00 00 00  00 00 00 00")),
        (0x198, hex("0c 00 0c 00  00 00 00 00  00 00 00 00")),
        (0x1A4, hex("f4 01 00 00")),
        (0x1A8, vec![0; 0x10]),
        (0x1B8, hex("2c 03 00 00")),
        (0x1BC, vec![0; 0x224]),
        (0x3E0, hex("ff ff ff ff  ff ff ff ff")),
        (0x3E8, hex("00 00 00 00  00 00 00 00  ff ff ff ff  00 00 00 00")),
        (0x3F8, hex("00 00 00 00  00 00 00 00  00 00 00 00  00 00 00 00")),
        (0x408, hex("ff ff ff ff  00 00 00 00")),
        // Back: ExitProc, its descriptor and release tables.
        (0x410, hex("14 00 00 00")),
        (0x414, hex("00 00 00 00  04 00  00 00  04 00  24 00  00 00  00 00  00 00  00 00")),
        (0x428, hex("00 00 00 00")),
        (0x42C, hex(empty_tables)),
        (0x438, hex(empty_tables)),
        // Helper: call constant 0, then 1 into its own module's data at 4. Its descriptor's
        // flag word is 2 for text comparison.
        (0x444, hex("0a 00 00 00 00 | f5 01 00 00 00 | 99 08 00 04 00 | 14")),
        (0x454, hex("00 00 00 00  04 00  00 00  10 00  24 00  02 00  00 00  00 00  00 00")),
        (0x468, hex("00 00 00 00")),
        (0x46C, hex(empty_tables)),
        (0x478, hex(empty_tables)),
        // Main: 5 into constant 0, call constant 1, then constant 0 into its own data at 0.
        (0x484, hex("f5 05 00 00 00 | 7b 00 00 | 0a 01 00 00 00 | 76 00 00 | 99 08 00 00 00")),
        (0x499, hex("14 00 00")),
        (0x49C, hex("00 00 00 00  04 00  00 00  18 00  24 00  00 00  00 00  00 00  00 00")),
        (0x4B0, hex("00 00 00 00")),
        (0x4B4, hex(empty_tables)),
        (0x4C0, hex(empty_tables)),
    ]);
    assert_eq!(text.data, expected);
    assert_eq!(
        relocations(text),
        [
            (0x002, ".idata$5+0x0"),
            (0x008, ".idata$5+0x4"),
            // Module2's object information.
            (0x014, ".text+0xbc"),
            (0x028, ".text+0x140"),
            (0x02C, ".bss+0x10"),
            (0x034, ".text+0x4c"),
            (0x044, ".text+0x48"),
            // Its constant is the stub of Back, in Module1.
            (0x048, ".text+0xb0"),
            (0x04C, ".text+0x454"),
            (0x051, ".text+0x454"),
            (0x056, ".text+0x6"),
            // Module1's object information.
            (0x060, ".text+0xbc"),
            (0x074, ".text+0x110"),
            (0x078, ".bss+0x0"),
            (0x080, ".text+0x9c"),
            (0x090, ".text+0x94"),
            // `total` lies 4 bytes into Module2's data; then the stub of Helper.
            (0x094, ".bss+0x1c"),
            (0x098, ".text+0x50"),
            (0x09C, ".text+0x49c"),
            (0x0A0, ".text+0x414"),
            (0x0A5, ".text+0x49c"),
            (0x0AA, ".text+0x6"),
            (0x0B1, ".text+0x414"),
            (0x0B6, ".text+0x6"),
            // Object table.
            (0x0C0, ".bss+0x34"),
            (0x0C4, ".text+0x3e8"),
            (0x0D0, ".bss+0x24"),
            (0x0EC, ".text+0x110"),
            (0x0FC, ".text+0x180"),
            // The two descriptors.
            (0x110, ".text+0x5c"),
            (0x118, ".text+0x18c"),
            (0x120, ".bss+0x8"),
            (0x128, ".text+0x170"),
            (0x140, ".text+0x10"),
            (0x148, ".text+0x198"),
            (0x150, ".bss+0x18"),
            (0x158, ".text+0x178"),
            // Root record and project information.
            (0x1A8, ".text+0xbc"),
            (0x1B0, "VB@BTXT"),
            (0x1B4, "VB@ETXT"),
            (0x1BC, ".bss+0x0"),
            (0x1C0, ".text+0x0"),
            (0x3D8, ".text+0x10"),
            (0x3EC, ".text+0xbc"),
            (0x3F8, ".text+0x3e0"),
            // Each procedure descriptor's object information.
            (0x414, ".text+0x5c"),
            (0x454, ".text+0x10"),
            (0x49C, ".text+0x5c"),
        ]
    );
}

#[test]
fn a_qualified_call_compiles_like_an_unqualified_one() {
    let other = parse("Module2", "Public n As Long\nSub Helper()\nEnd Sub\n");
    let object = |text: &str| {
        let main = parse("Module1", text);
        compile(project(vec![main.module(), other.module()])).unwrap()
    };
    let plain = object("Sub Main()\n    n = 1\n    Helper\nEnd Sub\n");
    assert_eq!(object("Sub Main()\n    Module2.n = 1\n    Module2.Helper\nEnd Sub\n"), plain);
    assert_eq!(
        object("Sub Main()\n    Project1.Module2.n = 1\n    Project1.Module2.Helper\nEnd Sub\n"),
        plain
    );
}

#[test]
fn a_name_two_modules_declare_needs_its_module() {
    let main = parse("Module1", "Sub Main()\n    Helper\nEnd Sub\n");
    let qualified = parse("Module1", "Sub Main()\n    Module2.Helper\nEnd Sub\n");
    let second = parse("Module2", "Sub Helper()\nEnd Sub\n");
    let third = parse("Module3", "Sub Helper()\nEnd Sub\n");
    let object = |first: &Source| {
        compile(project(vec![first.module(), second.module(), third.module()]))
    };
    assert!(object(&qualified).is_ok());
    match object(&main) {
        Err(CompileError::AmbiguousName { module, name }) => {
            assert_eq!((module.as_str(), name.as_str()), ("Module1", "helper"));
        }
        other => panic!("{:?}", other.map(|_| ())),
    }
}

#[test]
fn a_private_member_of_another_module_is_not_reached() {
    let main = parse("Module1", "Sub Main()\n    Helper\nEnd Sub\n");
    let other = parse("Module2", "Private Sub Helper()\nEnd Sub\n");
    match compile(project(vec![main.module(), other.module()])) {
        Err(CompileError::Lower { module, .. }) => assert_eq!(module, "Module1"),
        other => panic!("{:?}", other.map(|_| ())),
    }
}

/// The object file of two modules built from these texts.
fn two_modules(first: &str, second: &str) -> Result<Vec<u8>, CompileError> {
    let first = parse("Module1", first);
    let second = parse("Module2", second);
    compile(project(vec![first.module(), second.module()]))
}

/// A public constant of another module is its value where it is used, bare or qualified by
/// its module, and takes no storage in the module that declares it.
#[test]
fn a_public_constant_of_another_module_is_its_value() {
    let users = |number: &str, text: &str| {
        format!(
            "Dim n As Integer\nDim s As String\n\nSub Main()\n    n = {number}\n    s = {text}\nEnd Sub\n"
        )
    };
    let constants = "Public Const Limit As Integer = 7\nPublic Const Title As String = \"hi\"\n\
                     Public kept As Long\n";
    let plain = "Public kept As Long\n";
    let literal = two_modules(&users("7", "\"hi\""), plain).unwrap();
    for (number, text) in [
        ("Limit", "Title"),
        ("Module2.Limit", "Module2.Title"),
        ("Project1.Module2.Limit", "Project1.Module2.Title"),
        ("Project1.Limit", "Project1.Title"),
    ] {
        let named = two_modules(&users(number, text), constants).unwrap();
        assert_eq!(named, literal, "{number}, {text}");
    }
}

#[test]
fn a_private_constant_of_another_module_is_not_in_scope() {
    let user = "Option Explicit\nDim n As Integer\n\nSub Main()\n    n = Limit\nEnd Sub\n";
    for constant in ["Private Const Limit As Integer = 7\n", "Const Limit As Integer = 7\n"] {
        match two_modules(user, constant) {
            Err(CompileError::Lower { module, error }) => {
                assert_eq!((module.as_str(), format!("{:?}", error.kind)), ("Module1", "Unresolved".into()));
            }
            Err(CompileError::Binding { module, diagnostics }) => {
                panic!("{module}: {diagnostics:?}")
            }
            other => panic!("{:?}", other.map(|object| object.len())),
        }
    }
}
