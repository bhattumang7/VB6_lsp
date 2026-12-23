//! `Enum` and class types of the parameters and results of a class's procedures.

mod common;

use common::*;
use vb6_compile::*;
use vb6_image::{ArenaId, Ref};
use vb6_sema::sema::VbaType;
use vb6_typelib::write::NamedType;

const HEAD: &str = "Attribute VB_GlobalNameSpace = False\n\
Attribute VB_Creatable = True\n\
Attribute VB_PredeclaredId = False\n\
Attribute VB_Exposed = False\n\
Option Explicit\n";

fn record(record: usize) -> Ref {
    Ref { arena: ArenaId(0), record, offset: 0 }
}

fn named_class() -> MethodParameter {
    MethodParameter {
        name: "a".to_owned(),
        // The automation type of an object, and the element of a class.
        ty: PublicType { automation: 9, element: 0x13 },
        shape: ParameterShape::Single,
        named: Some(NamedType::Class("Thing".to_owned())),
        by_value: false,
        optional: false,
        default: None,
    }
}

fn long() -> MethodParameter {
    MethodParameter {
        name: "n".to_owned(),
        ty: public_type(&VbaType::Long).unwrap(),
        named: None,
        by_value: true,
        ..named_class()
    }
}

/// The type elements and what they point to, of a `Sub` with `parameters`.
fn described(parameters: Vec<MethodParameter>) -> (Vec<u8>, Vec<(u32, Ref)>) {
    let names: Vec<Ref> = (0..parameters.len()).map(record).collect();
    let sub = ClassProcedure {
        name: "Go".to_owned(),
        public: true,
        handles: None,
        kind: ProcedureKind::Sub,
        result: None,
        result_named: None,
        parameters,
    };
    let place = MethodPlace { id: 0x6003_0000, slot: 0x1C };
    let object_info = |name: &str| {
        assert_eq!(name, "Thing");
        record(9)
    };
    let method = method_description(&sub, place, &names, &object_info).unwrap();
    (method.data[0x20..].to_vec(), method.element_links.into_iter().collect())
}

#[test]
fn a_class_element_is_followed_by_the_class_at_the_next_doubleword() {
    // The elements start after the status, `before` bytes of them ahead of the class.
    for (before, pointer) in [(0, 0x24), (1, 0x24), (2, 0x24), (3, 0x28)] {
        let mut parameters = vec![long(); before];
        parameters.push(named_class());
        let (data, links) = described(parameters);

        let mut expected = vec![0x1E];
        expected.extend(vec![0x08; before]);
        expected.push(0x33);
        expected.resize(pointer + 4 - 0x20, 0);
        assert_eq!(data, expected, "{before}");
        assert_eq!(links, [(pointer as u32, record(9))], "{before}");
    }
}

#[test]
fn the_class_of_an_array_follows_its_number_of_dimensions() {
    for (before, pointer) in [(0, 0x24), (1, 0x28), (2, 0x28), (3, 0x28)] {
        let mut parameters = vec![long(); before];
        parameters.push(MethodParameter { shape: ParameterShape::Array, ..named_class() });
        let (data, links) = described(parameters);

        let mut expected = vec![0x1E];
        expected.extend(vec![0x08; before]);
        expected.push(0x73);
        expected.resize(pointer + 4 - 0x20, 0);
        assert_eq!(data, expected, "{before}");
        assert_eq!(links, [(pointer as u32, record(9))], "{before}");
    }
}

#[test]
fn elements_follow_the_class_pointer() {
    let by_value = MethodParameter { by_value: true, ..named_class() };
    let optional = MethodParameter { optional: true, ..named_class() };
    let (data, links) = described(vec![by_value, long(), optional]);
    assert_eq!(data, [0x1E, 0x13, 0, 0, 0, 0, 0, 0, 0x08, 0xB3, 0, 0, 0, 0, 0, 0]);
    assert_eq!(links, [(0x24, record(9)), (0x2C, record(9))]);
}

/// A program of a standard module and two private classes.
fn build(module: &str, first: &str, second: &str) -> Result<Vec<u8>, CompileError> {
    let main = parse_bytes("Module1", format!("{module}Sub Main()\nEnd Sub\n").as_bytes());
    let first = parse_bytes("Class1", format!("{HEAD}{first}").as_bytes());
    let second = parse_bytes("Class2", format!("{HEAD}{second}").as_bytes());
    let classes = [(1, [0xA1; 16], [0xB1; 16]), (2, [0xA2; 16], [0xB2; 16])].map(
        |(module, build_id, interface_id)| ClassModule {
            module,
            identity: ClassIdentity { build_id, interface_id },
            has_qualified_procedures: false,
        },
    );
    compile_project_with_classes(
        project(vec![main.module(), first.module(), second.module()]),
        &classes,
        start,
        b"a.obj",
        0x1234_5678,
    )
}

/// Where the relocation at `at` of `.text` points, within `.text`.
fn follow(object: &Object, at: u32) -> u32 {
    let relocations = relocations(object.section(".text"));
    let (_, target) = relocations.into_iter().find(|&(place, _)| place == at).expect("linked");
    u32::from_str_radix(target.strip_prefix(".text+0x").unwrap(), 16).unwrap()
}

/// The object information of each class, in module order.
fn object_infos(object: &Object) -> Vec<u32> {
    let linked = relocations(object.section(".text"));
    let target = |at: u32| {
        let (_, target) = linked.iter().find(|&&(place, _)| place == at)?;
        u32::from_str_radix(target.strip_prefix(".text+0x")?, 16).ok()
    };
    let text = &object.section(".text").data;
    let mut found: Vec<(u16, u32)> = linked
        .iter()
        .filter_map(|&(at, _)| {
            let info = at.checked_sub(0x0C)?;
            let private = target(at)?;
            (target(private + 4) == Some(info)).then(|| {
                let index = text[info as usize + 2..][..2].try_into().unwrap();
                (u16::from_le_bytes(index), info)
            })
        })
        .collect();
    found.sort_unstable();
    found.into_iter().map(|(_, info)| info).collect()
}

/// The description of the first procedure of the class at `info`.
fn first_description(object: &Object, info: u32) -> u32 {
    let private = follow(object, info + 0x0C);
    follow(object, follow(object, private + 0x18))
}

fn bytes(object: &Object, at: u32, len: u32) -> Vec<u8> {
    object.section(".text").data[at as usize..(at + len) as usize].to_vec()
}

#[test]
fn an_enum_is_described_as_a_long() {
    let module = "Public Enum Shade\n    Dark\nEnd Enum\n";
    let class = |ty: &str, other: &str| {
        format!(
            "Private Enum Colour\n    Red\nEnd Enum\n\
             Public Function F(ByVal a As {ty}, b As {other}, c() As {ty}) As {other}\n\
             F = a\nEnd Function\n"
        )
    };
    let with_enums = build(module, &class("Colour", "Shade"), "").unwrap();
    let with_longs = build(module, &class("Long", "Long"), "").unwrap();
    assert_eq!(with_enums, with_longs);

    let object = read(&with_enums);
    let description = first_description(&object, object_infos(&object)[0]);
    // The status, `ByVal`, `ByRef`, the array with its word of dimensions, and the result.
    assert_eq!(bytes(&object, description + 0x20, 7), hex("1e 08 28 68 00 00 28"));
}

#[test]
fn an_enum_declared_in_a_class_adds_nothing_to_the_program() {
    let procedures = "Public Sub Go()\nEnd Sub\n";
    let enums = "Public Enum A\n    First = 3\nEnd Enum\nPrivate Enum B\n    Second\nEnd Enum\n";
    let with = build("", &format!("{enums}{procedures}"), "").unwrap();
    assert_eq!(with, build("", procedures, "").unwrap());
}

#[test]
fn a_class_type_points_to_the_object_information_of_the_class() {
    let second = "Public Function F(ByVal a As Class1, b As Class2) As Class1\nEnd Function\n";
    let object = read(&build("", "", second).unwrap());
    let infos = object_infos(&object);
    let description = first_description(&object, infos[1]);

    // Three with the result, which the second byte counts.
    assert_eq!(bytes(&object, description, 4), hex("0c 01 1d 00"));
    assert_eq!(bytes(&object, description + 0x20, 4), hex("1e 13 00 00"));
    assert_eq!(follow(&object, description + 0x24), infos[0]);
    assert_eq!(bytes(&object, description + 0x28, 4), hex("33 00 00 00"));
    assert_eq!(follow(&object, description + 0x2C), infos[1]);
    assert_eq!(bytes(&object, description + 0x30, 4), hex("33 00 00 00"));
    assert_eq!(follow(&object, description + 0x34), infos[0]);
}

#[test]
fn a_class_of_a_later_module_is_refused() {
    for procedure in [
        "Public Sub Go(a As Class2)\nEnd Sub\n",
        "Private Sub Go(a() As Class2)\nEnd Sub\n",
        "Public Function Go() As Class2\nEnd Function\n",
    ] {
        let found = build("", procedure, "");
        assert!(
            matches!(
                &found,
                Err(CompileError::Unsupported(Unsupported::ModuleOrder { module }))
                    if module == "Class1"
            ),
            "{procedure}: {found:?}"
        );
    }
}

#[test]
fn defaults_of_enum_and_class_parameters_are_refused() {
    for procedure in [
        "Public Enum E\n    A\nEnd Enum\nPublic Sub Go(Optional x As E = 0)\nEnd Sub\n",
        "Public Sub Go(Optional x As Class1 = Nothing)\nEnd Sub\n",
        "Public Sub Go(x As Unknown)\nEnd Sub\n",
    ] {
        let found = build("", procedure, "");
        assert!(found.is_err(), "{procedure}");
    }
    build("", "Public Sub Go(Optional x As Class1)\nEnd Sub\n", "").unwrap();
}
