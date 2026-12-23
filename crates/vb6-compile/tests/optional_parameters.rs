//! Classes whose procedures have `Optional` parameters.

mod common;

use common::*;
use encoding_rs::WINDOWS_1252;
use vb6_compile::*;
use vb6_sema::sema::VbaType;
use vb6_typelib::write::{Parameter, Passing, TypeDesc, Value};

const HEAD: &str = "Attribute VB_Name = \"Class1\"\n\
Attribute VB_GlobalNameSpace = False\n\
Attribute VB_Creatable = True\n\
Attribute VB_PredeclaredId = False\n\
Attribute VB_Exposed = False\n\
Option Explicit\n";

fn build(body: &str) -> Result<Vec<u8>, CompileError> {
    let main = parse("Module1", "Sub Main()\n    Dim x As Long\n    x = 1\nEnd Sub\n");
    let class = parse("Class1", &format!("{HEAD}{body}"));
    let identity = ClassIdentity { build_id: [0xA1; 16], interface_id: [0xB2; 16] };
    compile_project_with_classes(
        project(vec![main.module(), class.module()]),
        &[ClassModule { module: 1, identity, has_qualified_procedures: false }],
        start,
        b"a.obj",
        0x1234_5678,
    )
}

fn le32(bytes: &[u8], at: u32) -> u32 {
    let at = at as usize;
    u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap())
}

/// Where the relocation at `at` of `.text` points, within `.text`.
fn follow(object: &Object, at: u32) -> Option<u32> {
    let relocations = relocations(object.section(".text"));
    let (_, target) = relocations.into_iter().find(|&(place, _)| place == at)?;
    let offset = target.strip_prefix(".text+0x")?;
    Some(u32::from_str_radix(offset, 16).unwrap())
}

/// The descriptions of the procedures of the one class.
fn description(object: &Object, index: u32) -> u32 {
    let private = relocations(object.section(".text"))
        .into_iter()
        .find_map(|(at, _)| {
            let info = at.checked_sub(0x0C)?;
            let private = follow(object, at)?;
            (follow(object, private + 4) == Some(info)).then_some(private)
        })
        .expect("one class");
    let methods = follow(object, private + 0x18).unwrap();
    follow(object, methods + 4 * index).unwrap()
}

fn text_at(object: &Object, at: u32, len: u32) -> &[u8] {
    &object.section(".text").data[at as usize..(at + len) as usize]
}

/// The constants of the description at `at`: the length, then a pointer to the bytes after it.
fn constants(object: &Object, at: u32) -> Option<Vec<u8>> {
    let blob = follow(object, at + 8)?;
    assert_eq!(follow(object, blob + 4), Some(blob + 8));
    let length = le32(&object.section(".text").data, blob);
    Some(text_at(object, blob + 8, length).to_vec())
}

#[test]
fn optional_parameters_are_marked_and_their_defaults_kept() {
    let object = read(
        &build(
            "Public Sub Go(ByVal a As Long, Optional ByVal b As Long = 5, Optional c, \
             Optional d As String = \"ab\", Optional e, Optional f)\nEnd Sub\n",
        )
        .unwrap(),
    );
    let go = description(&object, 0);

    // Six parameters, and the last two are `Variant`s without a default.
    assert_eq!(text_at(&object, go, 0x10), hex("18 08 1d 00 ff ff 00 00 00 00 00 00 00 00 03 60"));
    assert_eq!(text_at(&object, go + 0x20, 7), hex("1e 08 88 af b0 af af"));
    // `b`, an empty value for `c`, then `d`.
    assert_eq!(constants(&object, go), Some(hex("03 00 05 00 00 00 00 00 08 00 02 00 61 62")));
}

#[test]
fn a_function_counts_the_optional_variants_beside_its_result() {
    let object = read(
        &build(
            "Public Function F(Optional v) As Long\nEnd Function\n\
             Public Sub G(Optional v, Optional ByVal n As Integer)\nEnd Sub\n\
             Private Sub H(Optional v = 1)\nEnd Sub\n",
        )
        .unwrap(),
    );
    let f = description(&object, 0);
    assert_eq!(text_at(&object, f, 2), hex("08 05"));
    assert_eq!(text_at(&object, f + 0x20, 3), hex("1e af 28"));
    assert_eq!(constants(&object, f), None);
    // A parameter that is not a `Variant` starts the count again.
    let g = description(&object, 1);
    assert_eq!(text_at(&object, g, 2), hex("08 00"));
    assert_eq!(constants(&object, g), None);
}

fn parameter(ty: VbaType, default: Option<Value>) -> MethodParameter {
    let ty = public_type(&ty).unwrap();
    let shape = ParameterShape::Single;
    MethodParameter { name: "p".to_owned(), ty, shape, named: None, by_value: true, optional: true, default }
}

#[test]
fn each_type_of_default_is_stored_after_its_type() {
    let long = |default| parameter(VbaType::Variant, Some(default));
    let parameters = [
        long(Value::Integer(2, -2)),
        long(Value::Integer(3, 0x0102_0304)),
        long(Value::Integer(11, -1)),
        long(Value::Single(1.5)),
        long(Value::Double(2.0)),
        long(Value::Integer(6, 50_000)),
        long(Value::Date(2.0)),
        long(Value::String("abc".to_owned())),
        long(Value::String(String::new())),
        long(Value::Empty),
        long(Value::Null),
        parameter(VbaType::Variant, None),
    ];
    let expected = [
        "02 00 fe ff",
        "03 00 04 03 02 01",
        "0b 00 ff ff",
        "04 00 00 00 c0 3f",
        "05 00 00 00 00 00 00 00 00 40",
        "06 00 50 c3 00 00 00 00 00 00",
        "07 00 00 00 00 00 00 00 00 40",
        "08 00 03 00 61 62 63 00",
        "08 00 00 00",
        "00 00",
        "01 00",
    ]
    .join(" ");
    let stored = default_constants(&parameters, WINDOWS_1252).unwrap();
    assert_eq!(stored, Some(vec![hex(&expected)]));
    assert_eq!(default_constants(&[parameter(VbaType::Variant, None)], WINDOWS_1252).unwrap(), None);
}

#[test]
fn a_type_library_is_told_of_optional_parameters_and_defaults() {
    let class = parse(
        "Class1",
        &format!("{HEAD}Public Sub Go(Optional ByVal a As Long = 7, Optional b)\nEnd Sub\n"),
    );
    let declarations = class_member_declarations(&class.module(), false).unwrap();
    let declared = |name: &str, automation, passing, default| Parameter {
        name: name.to_owned(),
        ty: TypeDesc::Simple(automation),
        passing,
        optional: true,
        default,
        param_array: false,
    };
    assert_eq!(
        declarations.procedures[0].params,
        [
            declared("a", 3, Passing::ByVal, Some(Value::Integer(3, 7))),
            declared("b", 12, Passing::ByRef, None),
        ]
    );
}

#[test]
fn defaults_that_are_not_implemented_are_refused() {
    for parameter in [
        "Optional a As Byte = 1",
        "Optional a As Variant = Nothing",
        "Optional a As Object = Nothing",
    ] {
        let refused = build(&format!("Public Sub Go({parameter})\nEnd Sub\n"));
        let module = "Class1".to_owned();
        assert!(
            matches!(&refused, Err(CompileError::Unsupported(part))
                if *part == Unsupported::ClassMember { module: module.clone() }),
            "{parameter}: {refused:?}"
        );
    }
}

/// The code of a procedure with a `ParamArray` is not implemented.
#[test]
fn the_code_of_a_param_array_procedure_is_refused() {
    let refused = build("Public Sub Go(ParamArray a())\nEnd Sub\n");
    assert!(
        matches!(&refused, Err(CompileError::Lower { module, .. }) if module == "Class1"),
        "{refused:?}"
    );
}
