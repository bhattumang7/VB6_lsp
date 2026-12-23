//! Projects with class modules that declare no more than variables.

mod common;

use common::*;
use vb6_sema::frontend::parser::ModuleKind;
use vb6_compile::*;

fn identity() -> ClassIdentity {
    ClassIdentity {
        build_id: [0xA1; 16],
        interface_id: [0xB2; 16],
    }
}

fn class_at(module: usize) -> ClassModule {
    ClassModule { module, identity: identity(), has_qualified_procedures: false }
}

const CLASS: &str = "Attribute VB_Name = \"Class1\"\n\
Attribute VB_GlobalNameSpace = False\n\
Attribute VB_Creatable = True\n\
Attribute VB_PredeclaredId = False\n\
Attribute VB_Exposed = False\n\
Option Explicit\n";

fn program(class: &str) -> Object {
    let main = parse("Module1", "Sub Main()\n    Dim x As Long\n    x = 1\nEnd Sub\n");
    let class = parse("Class1", class);
    let bytes = compile_project_with_classes(
        project(vec![main.module(), class.module()]),
        &[class_at(1)],
        start,
        b"a.obj",
        0x1234_5678,
    )
    .unwrap();
    read(&bytes)
}

/// The relocations of `.text` from `from` up to `to`, their places counted from `from`.
fn relocated(object: &Object, from: u32, to: u32) -> Vec<(u32, String)> {
    relocations(object.section(".text"))
        .into_iter()
        .filter(|(at, _)| (from..to).contains(at))
        .map(|(at, target)| (at - from, target.to_owned()))
        .collect()
}

fn expected(list: &[(u32, &str)]) -> Vec<(u32, String)> {
    list.iter().map(|&(at, target)| (at, target.to_owned())).collect()
}

#[test]
fn the_object_information_of_an_empty_class() {
    let object = program(CLASS);
    let text = &object.section(".text").data;
    let (info, end) = (0x6C, 0x134);

    let record = joined(&[
        (0x00, hex("01 00 01 00 | 00 00 00 00 | 00 00 00 00 | 00 00 00 00")),
        (0x10, hex("ff ff ff ff | 00 00 00 00")),
        (0x18, vec![0; 0x20]),
        // One coclass, one interface, no source interface, one event source.
        (0x38, hex("01 00 00 00 | 00 00 00 00 | 00 00 00 00 | 00 00 00 00")),
        (0x48, hex("01 00 00 00 | 00 00 00 00 | 00 00 00 00 | 00 00 00 00")),
        (0x58, hex("01 00 00 00 | 00 00 00 00 | 00 00 00 00 | 0c 00 10 00")),
        (0x68, hex("00 00 00 00 | 00 00 00 00 | 00 00 00 00 | 00 00 00 00")),
        // The coclass and interface lists.
        (0x78, vec![0; 8]),
        // The event source: flags and two events.
        (0x80, hex("40 00 02 00 | ff ff ff ff | 00 00 00 00 | ff ff ff ff")),
        (0x90, hex("00 00 00 00 | 00 00 00 00 | 00 00 00 00 | 00 00 00 00")),
        (0xA0, hex("00 00 00 00 | ff ff ff ff")),
        // Its event sink: three standard handlers and the two events.
        (0xA8, vec![0; 0x20]),
    ]);
    assert_eq!(&text[info..end], record.as_slice());

    assert_eq!(
        relocated(&object, info as u32, end as u32),
        expected(&[
            (0x04, ".text+0x134"),
            (0x0C, ".text+0x50c"),
            (0x18, ".text+0x1b8"),
            (0x1C, ".bss+0x10"),
            (0x34, ".text+0xe4"),
            (0x3C, ".text+0x220"),
            (0x44, ".text+0xe4"),
            (0x4C, ".text+0xec"),
            (0x54, ".text+0xe8"),
            (0x5C, ".text+0xec"),
            (0x68, ".text+0x114"),
            (0x6C, ".bss+0x32c"),
            (0x78, ".text+0x210"),
            (0x7C, ".text+0x230"),
            (0x88, ".text+0x240"),
            (0x98, ".text+0x114"),
            (0xA0, ".text+0x250"),
            (0xAC, ".text+0xec"),
            (0xB0, ".text+0x6c"),
            (0xB4, ".text+0xc"),
            (0xB8, ".text+0x12"),
            (0xBC, ".text+0x18"),
        ])
    );
}

#[test]
fn the_identifiers_name_and_data_description_of_an_empty_class() {
    let object = program(CLASS);
    let text = &object.section(".text").data;
    let records = joined(&[
        (0x00, hex("2a 3d fb fc fa a0 68 10 a7 38 08 00 2b 33 71 b5")),
        (0x10, vec![0xA1; 16]),
        (0x20, vec![0xB2; 16]),
        (0x30, hex("21 3d fb fc fa a0 68 10 a7 38 08 00 2b 33 71 b5")),
        (0x40, b"Class\0\0\0".to_vec()),
        // Nothing to release, 0x3C bytes an instance.
        (0x48, hex("0c 00 3c 00 00 00 00 00 00 00 00 00")),
    ]);
    assert_eq!(&text[0x210..0x264], records.as_slice());
}

#[test]
fn the_descriptor_of_an_empty_class() {
    for (options, flags) in [("", 0x0011_8003u32), ("Option Compare Text\n", 0x0011_8043)] {
        let object = program(&format!("{CLASS}{options}"));
        let text = &object.section(".text").data;
        let mut descriptor = joined(&[
            (0x00, hex("00 00 00 00 | ff ff ff ff")),
            (0x08, vec![0; 0x1C]),
            (0x24, 1252u32.to_le_bytes().to_vec()),
        ]);
        descriptor.extend(flags.to_le_bytes());
        descriptor.extend([0; 4]);
        assert_eq!(&text[0x1B8..0x1E8], descriptor.as_slice());
        assert_eq!(
            relocated(&object, 0x1B8, 0x1E8),
            expected(&[(0x00, ".text+0x6c"), (0x08, ".text+0x258"), (0x18, ".text+0x1f0")])
        );
        assert_eq!(&text[0x1F0..0x1F8], b"Class1\0\0");
    }
}

#[test]
fn the_private_object_of_an_empty_class() {
    let object = program(CLASS);
    let text = &object.section(".text").data;
    let record = joined(&[
        (0x00, hex("00 00 00 00 | 00 00 00 00 | ff ff ff ff")),
        (0x0C, vec![0; 0x2C]),
        // An instance of 0x3C bytes, aligned to 4, of a creatable class.
        (0x38, hex("3c 00 00 00 | 04 01 00 00")),
    ]);
    assert_eq!(&text[0x50C..], record.as_slice());
    // The member arrays are all empty.
    assert_eq!(
        relocated(&object, 0x50C, 0x54C),
        expected(&[
            (0x04, ".text+0x6c"),
            (0x18, ".text+0x4a0"),
            (0x20, ".text+0x4a0"),
            (0x24, ".text+0x4a0"),
            (0x28, ".text+0x4a0"),
        ])
    );
}

#[test]
fn the_storage_of_an_empty_class() {
    let object = program(CLASS);
    // The class has 0x14 bytes at 0x10, the part at 0x18 has a symbol of its own, and the event
    // link block of 0x28 bytes has one 0xC bytes in. Only the standard module has public storage.
    let in_storage: Vec<u32> = object
        .symbols
        .iter()
        .filter(|(_, section, _)| section == ".bss")
        .map(|&(_, _, value)| value)
        .collect();
    assert_eq!(in_storage, [0, 8, 0x338, 0x18]);
    assert_eq!(object.section(".bss").size, 0x354);
}

#[test]
fn a_project_may_hold_only_empty_classes() {
    let first = parse("First", "");
    let second = parse("Second", "");
    let bytes = compile_project_with_classes(
        project(vec![first.module(), second.module()]),
        &[class_at(0), class_at(1)],
        start,
        b"a.obj",
        0x1234_5678,
    )
    .unwrap();
    let text = read(&bytes).section(".text").data.clone();
    // The classes share the coclass and events identifiers and the name of the event source.
    let count = |needle: &[u8]| text.windows(needle.len()).filter(|window| *window == needle).count();
    assert_eq!(count(&hex("2a 3d fb fc fa a0 68 10")), 1);
    assert_eq!(count(&hex("21 3d fb fc fa a0 68 10")), 1);
    assert_eq!(count(b"Class\0"), 1);
    // Neither of the two says it is creatable.
    assert_eq!(count(&hex("3c 00 00 00 04 00 00 00")), 2);
}

fn refusal(class: &str) -> Unsupported {
    let class = parse("Class1", class);
    let result = compile_project_with_classes(
        project(vec![class.module()]),
        &[class_at(0)],
        start,
        b"a.obj",
        0x1234_5678,
    );
    match result {
        Err(CompileError::Unsupported(part)) => part,
        other => panic!("not refused: {other:?}"),
    }
}

#[test]
fn a_class_that_declares_anything_is_refused() {
    for text in [
        "Public Function F() As Long\nEnd Function\n",
        "Public Sub F(ByVal a As Long)\nEnd Sub\n",
        "Const C = 1\n",
        "Private Type T\n    a As Long\nEnd Type\n",
        "Enum E\n    A\nEnd Enum\n",
        "Private Declare Sub S Lib \"l\" ()\n",
    ] {
        let module = "Class1".to_owned();
        assert_eq!(refusal(text), Unsupported::ClassMember { module }, "{text}");
    }
}

const PRIVATE_VARIABLES: &str = "Attribute VB_Name = \"Class1\"\n\
Private b As Byte\n\
Private s As String, o As Object\n\
Private v As Variant\n";

#[test]
fn the_private_variables_of_a_class_are_counted_and_placed_in_its_instances() {
    let object = program(PRIVATE_VARIABLES);
    let text = &object.section(".text").data;

    // The private object ends the program's records, as for an empty class, but counts four
    // variables, none of them described, in instances of 0x58 bytes.
    let private = text.len() - 0x40;
    let expected = joined(&[
        (0x00, hex("00 00 00 00 | 00 00 00 00 | ff ff ff ff")),
        (0x0C, vec![0; 4]),
        (0x10, hex("04 00 00 00")),
        (0x14, vec![0; 0x24]),
        (0x38, hex("58 00 00 00 | 04 00 00 00")),
    ]);
    assert_eq!(&text[private..], expected.as_slice());

    // The variables have one pointer each, all null.
    let relocations = relocated(&object, private as u32, text.len() as u32);
    let array = relocations.iter().find(|(at, _)| *at == 0x20).unwrap().1.clone();
    let array = usize::from_str_radix(array.strip_prefix(".text+0x").unwrap(), 16).unwrap();
    assert_eq!(&text[array..array + 0x10], [0; 0x10]);
    assert_eq!(relocated(&object, array as u32, array as u32 + 0x10), Vec::new());

    // The description of the data: the instance size, then the variables to release by their
    // places in an instance.
    let data = hex(
        "18 00 58 00 | 00 00 03 00 | 00 00 00 00 | 38 00 01 00 | 3c 00 03 00 | 40 00 02 00",
    );
    assert_eq!(text.windows(data.len()).filter(|window| *window == data).count(), 1);
}

#[test]
fn a_variable_with_events_or_a_constant_beside_variables_is_refused() {
    // Only a class module may say `WithEvents`.
    let with_events = "Private a As Long\nPrivate WithEvents x As Thing\n";
    let public_with_events = "Public WithEvents x As Thing\n";
    let constant = "Private a As Long, b As Long\nConst C = 1\n";
    for text in [with_events, public_with_events, constant] {
        let class = parse_as(ModuleKind::Class, "Class1", text.as_bytes());
        let result = compile_project_with_classes(
            project(vec![class.module()]),
            &[class_at(0)],
            start,
            b"a.obj",
            0x1234_5678,
        );
        let module = "Class1".to_owned();
        match result {
            Err(CompileError::Unsupported(part)) => {
                assert_eq!(part, Unsupported::ClassMember { module }, "{text}")
            }
            other => panic!("not refused: {other:?}"),
        }
    }
}

/// The last eight bytes of the program's records: the end of the class's private object.
fn instance_facts(class: &str) -> Vec<u8> {
    let text = program(class).section(".text").data.clone();
    text[0x544..].to_vec()
}

#[test]
fn only_an_attribute_that_says_so_makes_a_class_creatable() {
    let name = "Attribute VB_Name = \"Class1\"\n";
    let creatable = hex("3c 00 00 00 04 01 00 00");
    let not_creatable = hex("3c 00 00 00 04 00 00 00");
    for (attributes, expected) in [
        ("", &not_creatable),
        ("Attribute VB_Creatable = False\n", &not_creatable),
        ("Attribute VB_Creatable = True\n", &creatable),
        ("Attribute VB_Creatable = 0\n", &not_creatable),
        ("Attribute VB_Creatable = -1\n", &creatable),
        ("Attribute VB_Creatable = 2\n", &creatable),
        // The last one counts.
        ("Attribute VB_Creatable = True\nAttribute VB_Creatable = False\n", &not_creatable),
        ("Attribute VB_Creatable = False\nAttribute VB_Creatable = True\n", &creatable),
    ] {
        assert_eq!(&instance_facts(&format!("{name}{attributes}")), expected, "{attributes}");
    }
}

#[test]
fn an_attribute_that_is_left_out_says_the_same_as_false() {
    // Every other attribute of a private class is False, so writing it changes nothing.
    let bare = program("Attribute VB_Name = \"Class1\"\nAttribute VB_Creatable = True\nOption Explicit\n");
    let full = program(CLASS);
    assert_eq!(bare.section(".text").data, full.section(".text").data);
}

#[test]
fn documentation_of_a_private_class_is_not_in_the_program() {
    let plain = program(CLASS);
    for attribute in [
        "Attribute VB_Description = \"About\"\n",
        "Attribute VB_Description = \"\"\n",
        "Attribute VB_HelpID = 12\n",
        "Attribute VB_HelpID = -1\n",
    ] {
        let documented = program(&format!("{CLASS}{attribute}"));
        assert_eq!(plain.section(".text").data, documented.section(".text").data, "{attribute}");
        assert_eq!(
            relocations(plain.section(".text")),
            relocations(documented.section(".text")),
            "{attribute}"
        );
    }
}

#[test]
fn a_class_that_is_not_private_is_refused() {
    for (text, attribute) in [
        ("Attribute VB_PredeclaredId = True\n", "VB_PredeclaredId"),
        ("Attribute VB_Exposed = True\n", "VB_Exposed"),
        ("Attribute VB_GlobalNameSpace = True\n", "VB_GlobalNameSpace"),
        ("Attribute VB_Creatable = \"x\"\n", "VB_Creatable"),
        ("Attribute VB_Exposed = -1\n", "VB_Exposed"),
        ("Attribute VB_Description = 1\n", "VB_Description"),
        ("Attribute VB_HelpID = \"1\"\n", "VB_HelpID"),
        ("Attribute VB_HelpID = True\n", "VB_HelpID"),
    ] {
        let (module, attribute) = ("Class1".to_owned(), attribute.to_owned());
        assert_eq!(refusal(text), Unsupported::ClassAttribute { module, attribute }, "{text}");
    }
}
