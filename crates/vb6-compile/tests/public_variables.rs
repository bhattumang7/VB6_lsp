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
            has_qualified_procedures: false,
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

/// `Module1`, `Class1` declaring `variables`, and an empty `Class2`.
fn compiled_with_two_classes(variables: &str) -> Result<Vec<u8>, CompileError> {
    let main = parse("Module1", "Sub Main()\nEnd Sub\n");
    let other = parse("Class2", "Attribute VB_Name = \"Class2\"\nOption Explicit\n");
    let class = format!("{HEADER}{variables}");
    let class = parse("Class1", class.leak());
    let identity = |module, seed: u8| ClassModule {
        module,
        identity: ClassIdentity { build_id: [seed; 16], interface_id: [seed + 1; 16] },
        has_qualified_procedures: false,
    };
    compile_project_with_classes(
        project(vec![main.module(), other.module(), class.module()]),
        &[identity(1, 0xC1), identity(2, 0xA1)],
        start,
        b"a.obj",
        0x1234_5678,
    )
}

/// The name of the module whose object information is at `info`.
fn module_of(object: &Object, info: usize) -> String {
    let text = &object.section(".text").data;
    let name = target(object, target(object, info + 0x18) + 0x18);
    let len = text[name..].iter().position(|&byte| byte == 0).unwrap();
    String::from_utf8(text[name..name + len].to_vec()).unwrap()
}

/// The private object and the object information of `Class1`. The two point at each other.
fn declaring_class(object: &Object) -> (usize, usize) {
    let links = relocations(object.section(".text"));
    let to = |place: usize| {
        let (_, to) = links.iter().find(|&&(at, _)| at as usize == place)?;
        usize::from_str_radix(to.strip_prefix(".text+0x")?, 16).ok()
    };
    links
        .iter()
        .filter_map(|&(at, _)| {
            let private = (at as usize).checked_sub(4)?;
            let info = to(at as usize)?;
            (to(info + 0x0C) == Some(private)).then_some((private, info))
        })
        .find(|&(_, info)| module_of(object, info) == "Class1")
        .expect("Class1 has a private object")
}

/// A stub of an `As New` variable at `offset` whose class is the constant `constant`, its two
/// addresses left out.
fn creating_stub(offset: u8, constant: u8) -> Vec<u8> {
    let mut bytes = hex("58 81 04 24 00 00 00 00 68 00 00 00 00 | 68 00 00 00 00 | 50 \
                         b9 00 00 00 00 ff e1");
    bytes[4] = offset;
    bytes[9] = constant;
    bytes
}

#[test]
fn public_variables_of_the_project_s_classes_are_described_and_accessed() {
    let object = read(
        &compiled_with_two_classes(
            "Public a As Class2\nPublic b As New Class2\nPublic c As New CLASS1\n\
             Public d As New Project1.Class2\nPublic e As Project1.Class1\n",
        )
        .unwrap(),
    );
    let text = &object.section(".text").data;
    let (private, info) = declaring_class(&object);

    // Two classes are made, so the constant table starts with one entry for each.
    assert_eq!(&text[info + 0x28..info + 0x30], hex("02 00 20 00 02 00 00 00"));
    assert_eq!(target(&object, info + 0x34), info + 0x78);
    let made: Vec<String> = (0..2)
        .map(|entry| module_of(&object, target(&object, info + 0x78 + 4 * entry)))
        .collect();
    assert_eq!(made, ["Class2", "Class1"]);

    // Each has a function to read it, one to assign it and one to `Set` it.
    assert_eq!(&text[info + 0x60..info + 0x64], hex("0f 00 00 00"));
    let array = target(&object, private + 0x20);
    let entries = target(&object, info + 0x68);
    let variables: [(u16, u32, &str, Option<u8>); 5] = [
        (0x1C, 0x34, "Class2", None),
        (0x28, 0x38, "Class2", Some(0)),
        (0x34, 0x3C, "Class1", Some(1)),
        (0x40, 0x40, "Class2", Some(0)),
        (0x4C, 0x44, "Class1", None),
    ];
    for (i, (slot, offset, class, constant)) in variables.into_iter().enumerate() {
        let at = target(&object, array + 4 * i);
        let mut expected = description(0x4003_0000 + i as u32, slot, offset, 0x13);
        expected.resize(0x20, 0);
        assert_eq!(&text[at..at + 0x20], expected, "variable {i}");
        assert_eq!(module_of(&object, target(&object, at + 0x1C)), class, "variable {i}");

        let ordinals: [u32; 3] = match constant {
            None => [305, 311, 313],
            Some(_) => [314, 315, 316],
        };
        for (number, ordinal) in ordinals.into_iter().enumerate() {
            let at = target(&object, entries + 4 * (3 * i + number));
            match constant {
                None => {
                    assert_eq!(&text[at..at + 15], stub(offset as u8), "variable {i}");
                    assert_eq!(routine(&object, at + 9), ordinal, "variable {i}");
                }
                Some(constant) => {
                    let expected = creating_stub(offset as u8, constant);
                    assert_eq!(&text[at..at + 26], expected, "variable {i}");
                    assert_eq!(target(&object, at + 0x0E), info + 0x78, "variable {i}");
                    assert_eq!(routine(&object, at + 0x14), ordinal, "variable {i}");
                }
            }
        }
    }
}

#[test]
fn a_class_without_as_new_variables_has_no_constants() {
    let object = read(&compiled_with_two_classes("Public a As Class2\n").unwrap());
    let text = &object.section(".text").data;
    let (_, info) = declaring_class(&object);
    assert_eq!(&text[info + 0x28..info + 0x30], [0; 8]);
}

#[test]
fn a_public_variable_of_a_type_that_is_not_a_class_of_the_project_is_refused() {
    for declared in ["x As Collection", "x As New Collection", "x(1) As Class2"] {
        let error = compiled_with_two_classes(&format!("Public {declared}\n")).unwrap_err();
        assert!(
            matches!(&error, CompileError::Lower { module, error }
                if module == "Class1" && error.kind == LowerErrorKind::Unresolved),
            "{declared}: {error:?}"
        );
    }
    // Another library's type of the same name as a class cannot be told from the class.
    let error = compiled_with_two_classes("Public x As Other.Class2\n").unwrap_err();
    let (module, name) = ("Class1".to_owned(), "class2".to_owned());
    assert!(
        matches!(&error, CompileError::Unsupported(part)
            if *part == Unsupported::TypeName { module, name }),
        "{error:?}"
    );
}

#[test]
fn a_private_variable_of_a_class_type_in_a_class_is_refused() {
    let variables = "Public x As Class2\nPrivate y As Class2\n";
    let error = compiled_with_two_classes(variables).unwrap_err();
    let module = "Class1".to_owned();
    assert!(
        matches!(&error, CompileError::Unsupported(part)
            if *part == Unsupported::ClassMember { module }),
        "{error:?}"
    );
}
