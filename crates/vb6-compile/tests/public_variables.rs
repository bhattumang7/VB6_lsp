//! The `Public` variables of class modules.

mod common;

use common::*;
use vb6_codegen::lower::LowerErrorKind;
use vb6_compile::*;

const HEADER: &str = "Attribute VB_Name = \"Class1\"\nOption Explicit\n";

fn compiled(main: &str, class: &str) -> Result<Vec<u8>, CompileError> {
    let main = parse("Module1", main);
    let class = parse("Class1", class);
    compile_project_with_classes(
        project(vec![main.module(), class.module()]),
        &[ClassModule {
            module: 1,
            identity: ClassIdentity { build_id: [0xA1; 16], interface_id: [0xB2; 16] },
        }],
        start,
        b"a.obj",
        0x1234_5678,
    )
}

fn program(variables: &'static str) -> Object {
    let class = format!("{HEADER}{variables}");
    read(&compiled("Sub Main()\nEnd Sub\n", &class).unwrap())
}

/// The place in `.text` that the pointer at `at` leads to.
fn target(object: &Object, at: usize) -> usize {
    let (_, to) = relocations(object.section(".text"))
        .into_iter()
        .find(|&(place, _)| place as usize == at)
        .unwrap_or_else(|| panic!("no pointer at {at:#x}"));
    usize::from_str_radix(to.strip_prefix(".text+0x").unwrap(), 16).unwrap()
}

/// What the pointers from `from` up to `from + len` lead to, their places counted from `from`.
fn pointers(object: &Object, from: usize, len: usize) -> Vec<(usize, String)> {
    relocations(object.section(".text"))
        .into_iter()
        .filter(|&(at, _)| (from..from + len).contains(&(at as usize)))
        .map(|(at, to)| (at as usize - from, to.to_owned()))
        .collect()
}

/// The ordinal of the runtime routine that the pointer at `at` imports. The pointer leads to
/// a `jmp` through an entry of the import table, which names the routine by number.
fn routine(object: &Object, at: usize) -> u32 {
    let through = target(object, at) + 2;
    let (_, entry) = relocations(object.section(".text"))
        .into_iter()
        .find(|&(place, _)| place as usize == through)
        .expect("the jump leads through the import table");
    let (name, offset) = entry.split_once("+0x").expect("a place in a section");
    let offset = usize::from_str_radix(offset, 16).unwrap();
    let bytes = &object.section(name).data[offset..offset + 4];
    u32::from_le_bytes(bytes.try_into().unwrap()) & 0xFFFF
}

/// A stub of a variable at `offset`, its routine's address left out.
fn stub(offset: u8) -> Vec<u8> {
    let mut bytes = hex("81 44 24 04 00 00 00 00 | b9 00 00 00 00 | ff e1");
    bytes[4] = offset;
    bytes
}

fn description(id: u32, slot: u16, offset: u32, element: u8) -> Vec<u8> {
    joined(&[
        (0x00, vec![0; 0x0C]),
        (0x0C, id.to_le_bytes().to_vec()),
        (0x10, hex("02 00")),
        (0x12, slot.to_le_bytes().to_vec()),
        (0x14, offset.to_le_bytes().to_vec()),
        (0x18, vec![element]),
    ])
}

#[test]
fn public_variables_are_described_and_given_accessors() {
    let object = program("Private c As Integer\nPublic a As Long\nPublic v As Variant\n");
    let text = &object.section(".text").data;

    // The private object counts all three variables, in instances of 0x54 bytes: the public
    // ones come first, `a` at 0x34 and `v` at 0x38, then `c` at 0x48.
    let private = text.len() - 0x40;
    assert_eq!(&text[private + 0x10..private + 0x18], hex("03 00 00 00 00 00 00 00"));
    assert_eq!(&text[private + 0x38..private + 0x40], hex("54 00 00 00 04 00 00 00"));

    // Descriptions in declaration order; the private variable has none.
    let array = target(&object, private + 0x20);
    let described: Vec<usize> =
        pointers(&object, array, 12).into_iter().map(|(at, _)| at).collect();
    assert_eq!(described, [4, 8]);
    for (item, id, slot, offset, element, name) in [
        (1, 0x4003_0001, 0x1C, 0x34, 0x08, b"a\0"),
        (2, 0x4003_0002, 0x24, 0x38, 0x0F, b"v\0"),
    ] {
        let at = target(&object, array + 4 * item);
        assert_eq!(&text[at..at + 0x19], description(id, slot, offset, element));
        assert_eq!(pointers(&object, at, 0x19).len(), 1);
        let spelled = target(&object, at);
        assert_eq!(&text[spelled..spelled + 2], name);
    }

    // The function table has five entries of the class's own: get and let of `a`, then get,
    // let and set of `v`.
    let info = target(&object, private + 4);
    assert_eq!(&text[info + 0x60..info + 0x64], hex("05 00 00 00"));
    let entries = target(&object, info + 0x68);
    let stubs: Vec<usize> = (0..5).map(|i| target(&object, entries + 4 * i)).collect();
    let a = stubs[0];
    let v = stubs[2];
    assert_eq!(stubs, [a, a + 15, v, v + 15, v + 30]);
    for (i, (&at, (offset, ordinal))) in stubs
        .iter()
        .zip([(0x34, 301), (0x34, 307), (0x38, 304), (0x38, 310), (0x38, 312)])
        .enumerate()
    {
        assert_eq!(&text[at..at + 15], stub(offset), "stub {i}");
        let imports = pointers(&object, at, 15);
        assert_eq!(imports.len(), 1, "stub {i}");
        assert_eq!(imports[0].0, 9, "stub {i}");
        assert_eq!(routine(&object, at + 9), ordinal, "stub {i}");
    }

    // The link block is 0xC bytes more than the function table of 0x30 bytes.
    let empty = program("");
    assert_eq!(object.section(".bss").size, empty.section(".bss").size + 5 * 4);
}

#[test]
fn every_variable_takes_a_number_whether_or_not_it_is_public() {
    let object =
        program("Public first As Long\nPrivate c As Integer, d As Integer\nPublic last As Long\n");
    let text = &object.section(".text").data;
    let private = text.len() - 0x40;
    let array = target(&object, private + 0x20);
    let described: Vec<usize> =
        pointers(&object, array, 16).into_iter().map(|(at, _)| at).collect();
    assert_eq!(described, [0, 12]);
    for (item, id, slot, offset, name) in
        [
        (0, 0x4003_0000, 0x1C, 0x34, &b"first\0"[..]),
        (3, 0x4003_0003, 0x24, 0x38, &b"last\0"[..]),
    ]
    {
        let at = target(&object, array + 4 * item);
        assert_eq!(&text[at..at + 0x19], description(id, slot, offset, 0x08));
        let spelled = target(&object, at);
        assert_eq!(&text[spelled..spelled + name.len()], name);
    }
}

#[test]
fn an_attribute_of_a_class_variable_is_refused() {
    for attribute in
        ["x.VB_VarDescription = \"text\"", "x.VB_VarHelpID = 3", "x.VB_VarUserMemId = 0"]
    {
        let class = format!("{HEADER}Public x As Long\nAttribute {attribute}\n");
        let error = compiled("Sub Main()\nEnd Sub\n", &class).unwrap_err();
        let module = "Class1".to_owned();
        assert!(
            matches!(&error, CompileError::Unsupported(part)
                if *part == Unsupported::ClassMember { module }),
            "{attribute}: {error:?}"
        );
    }
}

#[test]
fn each_type_has_its_element_and_routines() {
    for (declared, element, routines) in [
        ("Integer", 0x06, &[300, 306][..]),
        ("Boolean", 0x03, &[300, 306]),
        ("Long", 0x08, &[301, 307]),
        ("Single", 0x0A, &[301, 307]),
        ("Double", 0x0B, &[302, 308]),
        ("Currency", 0x0D, &[302, 308]),
        ("Date", 0x0C, &[302, 308]),
        ("String", 0x10, &[303, 309]),
        ("Variant", 0x0F, &[304, 310, 312]),
        ("Byte", 0x05, &[317, 318]),
        ("Object", 0x1B, &[305, 311, 313]),
    ] {
        let class = format!("{HEADER}Public x As {declared}\n");
        let object = read(&compiled("Sub Main()\nEnd Sub\n", &class).unwrap());
        let text = &object.section(".text").data;
        let private = text.len() - 0x40;
        let array = target(&object, private + 0x20);
        let at = target(&object, array);
        assert_eq!(&text[at..at + 0x19], description(0x4003_0000, 0x1C, 0x34, element));
        let info = target(&object, private + 4);
        let entries = target(&object, info + 0x68);
        assert_eq!(usize::from(text[info + 0x60]), routines.len(), "{declared}");
        for (i, &ordinal) in routines.iter().enumerate() {
            let stub_at = target(&object, entries + 4 * i);
            assert_eq!(&text[stub_at..stub_at + 15], stub(0x34), "{declared}");
            assert_eq!(routine(&object, stub_at + 9), ordinal, "{declared}");
        }
    }
}

#[test]
fn a_public_enum_variable_is_described_and_accessed_as_a_long() {
    let class = format!("{HEADER}Public x As Colour\nPublic y As COLOUR\n");
    let main = "Public Enum Colour\n    Red\nEnd Enum\nSub Main()\nEnd Sub\n";
    let object = read(&compiled(main, &class).unwrap());
    let text = &object.section(".text").data;
    let private = text.len() - 0x40;
    let array = target(&object, private + 0x20);
    for (item, id, slot, offset) in [(0, 0x4003_0000, 0x1C, 0x34), (1, 0x4003_0001, 0x24, 0x38)] {
        let at = target(&object, array + 4 * item);
        assert_eq!(&text[at..at + 0x19], description(id, slot, offset, 0x08));
    }
    let info = target(&object, private + 4);
    assert_eq!(&text[info + 0x60..info + 0x64], hex("04 00 00 00"));
    let entries = target(&object, info + 0x68);
    for (i, (offset, ordinal)) in
        [(0x34, 301), (0x34, 307), (0x38, 301), (0x38, 307)].into_iter().enumerate()
    {
        let at = target(&object, entries + 4 * i);
        assert_eq!(&text[at..at + 15], stub(offset), "stub {i}");
        assert_eq!(routine(&object, at + 9), ordinal, "stub {i}");
    }
}

#[test]
fn a_public_variable_of_another_type_is_refused() {
    for declared in ["x As String * 4", "x(3) As Long", "x() As Long"] {
        let class = format!("{HEADER}Public {declared}\n");
        let error = compiled("Sub Main()\nEnd Sub\n", &class).unwrap_err();
        let module = "Class1".to_owned();
        let name = "x".to_owned();
        assert!(
            matches!(&error, CompileError::Unsupported(part)
                if *part == Unsupported::PublicClassVariable { module, name }),
            "{declared}: {error:?}"
        );
    }
}

#[test]
fn the_name_of_a_class_variable_stands_for_nothing_elsewhere() {
    let class = format!("{HEADER}Public Total As Long\n");
    let error = compiled("Option Explicit\nSub Main()\n    Total = 1\nEnd Sub\n", &class)
        .unwrap_err();
    assert!(
        matches!(&error, CompileError::Lower { module, error }
            if module == "Module1" && error.kind == LowerErrorKind::Unresolved),
        "{error:?}"
    );
}
