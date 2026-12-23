//! The order the records of several modules stand in.

mod common;

use common::*;

/// The relocations of the code section that point at `range`.
fn pointed_at(object: &Object, range: std::ops::Range<u32>) -> Vec<(u32, u32)> {
    relocations(object.section(".text"))
        .into_iter()
        .filter_map(|(at, target)| {
            let offset = u32::from_str_radix(target.strip_prefix(".text+0x")?, 16).ok()?;
            range.contains(&offset).then_some((at, offset))
        })
        .collect()
}

/// Module by module: the records of what a module declares, then the literals of its code, then
/// the entries of its `Static` variables.
#[test]
fn each_module_has_its_declarations_ahead_of_its_literals_and_statics() {
    let one = parse(
        "Module1",
        "Declare Sub Beep Lib \"kernel32\" ()\nDim a As String\n\
         Sub S()\n    Static k As String\n    k = \"one\"\n    a = k\nEnd Sub\n",
    );
    let two = parse(
        "Module2",
        "Type R\n    s As String\nEnd Type\nDim b As String\nSub T()\n    b = \"two\"\nEnd Sub\n",
    );
    let object = read(&compile(project(vec![one.module(), two.module()])).unwrap());
    let expected = joined(&[
        // The first module's `Declare`: library, name, record and stub.
        (0x00, hex("09 00 00 00 | 6b 65 72 6e 65 6c 33 32 00 00 00 00")),
        (0x10, hex("05 00 00 00 | 42 65 65 70 00 00 00 00")),
        (0x1C, hex("00 00 00 00  00 00 00 00  00 00 04 00  00 00 00 00  00 00 00 00")),
        (0x30, vec![0; 4]),
        (0x34, hex("a1 00 00 00 00 0b c0 74 02 ff e0 68 00 00 00 00")),
        (0x44, hex("b8 00 00 00 00 ff d0 ff e0 00 00 00")),
        // Its variables, which the second module's are described the same as.
        (0x50, hex("10 00 08 00 00 00 01 00 00 00 00 00 00 00 01 00")),
        // Its literal.
        (0x60, hex("06 00 00 00 | 6f 00 6e 00 65 00 00 00")),
        // Its `Static` variable.
        (0x6C, hex("10 00 04 00 00 00 01 00 00 00 00 00 00 00 01 00")),
        // The second module's record layout, then its literal.
        (0x7C, hex("12 00 04 00 00 00 01 00 04 00 04 2c 00 00 01 04 01 00 00 00")),
        (0x90, hex("06 00 00 00 | 74 00 77 00 6f 00 00 00")),
    ]);
    assert_eq!(object.section(".text").data[0x18C..0x228], expected[..]);
    assert_eq!(
        pointed_at(&object, 0x1DC..0x228),
        [
            (0x58, 0x220),
            (0xA4, 0x1F0),
            (0x118, 0x1DC),
            (0x11C, 0x1F8),
            (0x148, 0x1DC),
        ]
    );
}

/// A module's record layouts come ahead of its `Declare` records, however they are written.
#[test]
fn record_layouts_come_ahead_of_declares_written_before_them() {
    let one = parse(
        "Module1",
        "Declare Sub Beep Lib \"kernel32\" ()\nType R\n    s As String\nEnd Type\n",
    );
    let object = read(&compile(project(vec![one.module()])).unwrap());
    let expected = joined(&[
        (0x00, hex("12 00 04 00 00 00 01 00 04 00 04 2c 00 00 01 04 01 00 00 00")),
        // The library, the name, the record and the stub.
        (0x14, hex("09 00 00 00 | 6b 65 72 6e 65 6c 33 32 00 00 00 00")),
        (0x24, hex("05 00 00 00 | 42 65 65 70 00 00 00 00")),
        (0x30, hex("00 00 00 00  00 00 00 00  00 00 04 00  00 00 00 00  00 00 00 00")),
    ]);
    assert_eq!(object.section(".text").data[0xEC..0xEC + expected.len()], expected[..]);
}
