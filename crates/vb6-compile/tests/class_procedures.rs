//! Private classes with `Sub`s that have no parameters.

mod common;

use common::*;
use vb6_compile::*;

const HEAD: &str = "Attribute VB_Name = \"Class1\"\n\
Attribute VB_GlobalNameSpace = False\n\
Attribute VB_Creatable = True\n\
Attribute VB_PredeclaredId = False\n\
Attribute VB_Exposed = False\n\
Option Explicit\n";

fn build_with(class: &str, qualified: bool) -> Result<Vec<u8>, CompileError> {
    let main = parse("Module1", "Sub Main()\n    Dim x As Long\n    x = 1\nEnd Sub\n");
    let class = parse("Class1", class);
    let identity = ClassIdentity { build_id: [0xA1; 16], interface_id: [0xB2; 16] };
    compile_project_with_classes(
        project(vec![main.module(), class.module()]),
        &[ClassModule { module: 1, identity, has_qualified_procedures: qualified }],
        start,
        b"a.obj",
        0x1234_5678,
    )
}

fn le32(bytes: &[u8], at: u32) -> u32 {
    let at = at as usize;
    u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap())
}

fn le16(bytes: &[u8], at: u32) -> u16 {
    let at = at as usize;
    u16::from_le_bytes(bytes[at..at + 2].try_into().unwrap())
}

/// Where the relocation at `at` of `.text` points, within `.text`.
fn follow(object: &Object, at: u32) -> Option<u32> {
    let relocations = relocations(object.section(".text"));
    let (_, target) = relocations.into_iter().find(|&(place, _)| place == at)?;
    let offset = target.strip_prefix(".text+0x")?;
    Some(u32::from_str_radix(offset, 16).unwrap())
}

/// The class's object information and private object, which point at each other.
fn class_records(object: &Object) -> (u32, u32) {
    let found: Vec<(u32, u32)> = relocations(object.section(".text"))
        .into_iter()
        .filter_map(|(at, _)| {
            let info = at.checked_sub(0x0C)?;
            let private = follow(object, at)?;
            (follow(object, private + 4) == Some(info)).then_some((info, private))
        })
        .collect();
    assert_eq!(found.len(), 1, "one class");
    found[0]
}

fn text_at(object: &Object, at: u32, len: u32) -> &[u8] {
    &object.section(".text").data[at as usize..(at + len) as usize]
}

/// The offset of the registered name of a stub.
fn symbol(object: &Object, name: &str) -> u32 {
    object.symbols.iter().find(|(symbol, _, _)| symbol == name).expect(name).2
}

#[test]
fn the_records_of_a_private_and_a_public_sub() {
    let source = format!(
        "{HEAD}Private v As Long\nPrivate Sub Hidden()\n    v = 1\nEnd Sub\nPublic Sub Go()\nEnd Sub\n"
    );
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;

    // The second module, two procedures, none counted, no constants.
    assert_eq!(le16(text, info), 1);
    assert_eq!(le16(text, info + 2), 1);
    assert_eq!(le16(text, info + 0x20), 2);
    assert_eq!(le16(text, info + 0x22), 0);
    assert_eq!(le16(text, info + 0x28), 0);
    // Two entries in the function table, and the handlers' places.
    assert_eq!(le16(text, info + 0x60), 2);
    assert_eq!(le16(text, info + 0x64), 0x0C);
    assert_eq!(le16(text, info + 0x66), 0x10);

    // The `Public` procedure comes first in the function table. Each entry is in its stub.
    let block = follow(&object, info + 0x68).unwrap();
    let go = symbol(&object, "?Go@Class1@@AAGXXZ");
    let hidden = symbol(&object, "?Hidden@Class1@@AAGXXZ");
    assert_eq!(hidden + 20, go, "the stubs are in declaration order");
    assert_eq!(follow(&object, block), Some(go + 7));
    assert_eq!(follow(&object, block + 4), Some(hidden + 7));
    // A stub takes nothing from the object it is given.
    for stub in [hidden, go] {
        assert_eq!(text_at(&object, stub, 10), hex("b8 00 00 00 00 66 3d 33 c0 ba"));
    }

    // An empty `Sub` of a class returns a status. The method table, in declaration order,
    // points at each descriptor, which follows the code and counts the instance alone.
    let table = follow(&object, info + 0x24).unwrap();
    let descriptor = follow(&object, table + 4).unwrap();
    assert_eq!(text_at(&object, descriptor - 4, 4), hex("13 00 00 00"));
    assert_eq!(follow(&object, descriptor), Some(info), "it names the object information");
    assert_eq!(le16(text, descriptor + 4), 4);

    // The private object: one variable, no events, a creatable class.
    assert_eq!(le16(text, private + 0x10), 1);
    assert_eq!(le16(text, private + 0x12), 0);
    assert_eq!(le32(text, private + 0x38), 0x40);
    assert_eq!(text[private as usize + 0x3D], 1);
    let methods = follow(&object, private + 0x18).unwrap();
    assert_eq!(follow(&object, methods), None, "a `Private` procedure is not described");
    assert_eq!(le32(text, methods), 0);
    let description = follow(&object, methods + 4).unwrap();
    // No parameters; its table entry is the first and it is `Public`; the second member.
    assert_eq!(text_at(&object, description, 4), hex("00 00 1d 00"));
    assert_eq!(text_at(&object, description + 4, 2), hex("ff ff"));
    assert_eq!(text_at(&object, description + 0x0C, 4), hex("01 00 03 60"));
    assert_eq!(text_at(&object, description + 0x20, 1), hex("1e"));

    // The module's descriptor lists a name for the `Public` procedure alone.
    let descriptor = follow(&object, info + 0x18).unwrap();
    assert_eq!(le32(text, descriptor + 0x1C), 2);
    let names = follow(&object, descriptor + 0x20).unwrap();
    assert_eq!(follow(&object, names), None);
    let name = follow(&object, names + 4).unwrap();
    assert_eq!(text_at(&object, name, 3), b"Go\0");
}

#[test]
fn a_class_with_only_private_subs_lists_no_names() {
    let source = format!("{HEAD}Private Sub Hidden()\nEnd Sub\n");
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;
    assert_eq!(le16(text, info + 0x20), 1);
    assert_eq!(le16(text, info + 0x60), 1);
    let descriptor = follow(&object, info + 0x18).unwrap();
    assert_eq!(le32(text, descriptor + 0x1C), 1);
    let names = follow(&object, descriptor + 0x20).unwrap();
    assert_eq!((follow(&object, names), le32(text, names)), (None, 0));
    let methods = follow(&object, private + 0x18).unwrap();
    assert_eq!((follow(&object, methods), le32(text, methods)), (None, 0));
}

#[test]
fn what_is_not_implemented_for_a_procedure_of_a_class_is_refused() {
    let module = "Class1".to_owned();
    for body in [
        "Public Sub Go(ByVal a As Long)\nEnd Sub\n",
        "Public Function Go() As Long\nEnd Function\n",
        "Private Function Go() As Long\nEnd Function\n",
        "Public Property Get Go() As Long\nEnd Property\n",
        "Private Sub Class_Initialize()\nEnd Sub\n",
        "Private Sub class_terminate()\nEnd Sub\n",
        "Public Sub Main()\nEnd Sub\n",
        "Public Sub Go()\nAttribute Go.VB_UserMemId = 0\nEnd Sub\n",
        "Public v As Long\nPublic Sub Go()\nEnd Sub\n",
    ] {
        let refused = build_with(&format!("{HEAD}{body}"), false);
        assert!(
            matches!(&refused, Err(CompileError::Unsupported(part))
                if *part == Unsupported::ClassMember { module: module.clone() }),
            "{body}: {refused:?}"
        );
    }
}

#[test]
fn a_friend_or_static_procedure_is_refused() {
    let source = format!("{HEAD}Public Sub Go()\nEnd Sub\n");
    let refused = build_with(&source, true);
    assert!(
        matches!(&refused, Err(CompileError::Unsupported(Unsupported::ClassMember { .. }))),
        "{refused:?}"
    );
}

#[test]
fn a_call_of_an_own_procedure_is_refused() {
    let source = format!("{HEAD}Public Sub Go()\n    Other\nEnd Sub\nPrivate Sub Other()\nEnd Sub\n");
    let refused = build_with(&source, false);
    assert!(
        matches!(
            &refused,
            Err(CompileError::Unsupported(Unsupported::Constant { .. }))
        ),
        "{refused:?}"
    );
}

#[test]
fn subs_without_a_keyword_are_public_and_private_ones_take_the_last_places() {
    let source = format!(
        "{HEAD}Private Sub A()\nEnd Sub\nSub B()\nEnd Sub\nPrivate Sub C()\nEnd Sub\nPublic Sub D()\nEnd Sub\n"
    );
    let object = read(&build_with(&source, false).unwrap());
    let (info, private) = class_records(&object);
    let text = &object.section(".text").data;
    assert_eq!(le16(text, info + 0x20), 4);
    assert_eq!(le16(text, info + 0x60), 4);

    // Every procedure has a stub, in declaration order.
    let stubs = ["A", "B", "C", "D"].map(|name| symbol(&object, &format!("?{name}@Class1@@AAGXXZ")));
    let [a, b, c, d] = stubs;
    assert_eq!([b, c, d], [a + 20, a + 40, a + 60]);
    for stub in stubs {
        assert_eq!(text_at(&object, stub, 10), hex("b8 00 00 00 00 66 3d 33 c0 ba"));
    }

    // The function table: `B` and `D`, then `A` and `C`.
    let table = follow(&object, info + 0x68).unwrap();
    let entries = [0, 4, 8, 12].map(|at| follow(&object, table + at));
    assert_eq!(entries, [b, d, a, c].map(|stub| Some(stub + 7)));

    // Only `B` and `D` are described, at their places in declaration order.
    let methods = follow(&object, private + 0x18).unwrap();
    for at in [methods, methods + 8] {
        assert_eq!((follow(&object, at), le32(text, at)), (None, 0));
    }
    let description = |at: u32| text_at(&object, follow(&object, at).unwrap(), 0x21).to_vec();
    assert_eq!(
        description(methods + 4),
        hex("00 00 1d 00 ff ff 00 00 00 00 00 00 01 00 03 60
             00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 1e")
    );
    assert_eq!(
        description(methods + 12),
        hex("00 00 21 00 ff ff 00 00 00 00 00 00 03 00 03 60
             00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 1e")
    );

    // The module's descriptor names the same two.
    let descriptor = follow(&object, info + 0x18).unwrap();
    assert_eq!(le32(text, descriptor + 0x1C), 4);
    let names = follow(&object, descriptor + 0x20).unwrap();
    for at in [names, names + 8] {
        assert_eq!((follow(&object, at), le32(text, at)), (None, 0));
    }
    for (at, name) in [(names + 4, b"B\0"), (names + 12, b"D\0")] {
        assert_eq!(text_at(&object, follow(&object, at).unwrap(), 2), name);
    }
}
