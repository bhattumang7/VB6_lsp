//! Calls of class methods: a plain variable passed `ByVal`, and calls whose
//! result would be discarded.

use std::collections::HashMap;

use vb6_codegen::{lower_module_with_classes, LowerErrorKind};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind_with_classes, ClassMemberSlot, ExternalClass, VbaType};

/// The code of a procedure running `call` after declaring `c` and `v`, where
/// `c.M` takes `ty` `ByVal` and returns `ret_type`.
fn lower_call(
    ty: VbaType,
    type_name: &str,
    ret_type: Option<VbaType>,
    call: &str,
) -> Result<Vec<u8>, LowerErrorKind> {
    lower_method_call((ty, true), type_name, ret_type, call)
}

/// As [`lower_call`], for a parameter that may be `ByRef`.
fn lower_method_call(
    param: (VbaType, bool),
    type_name: &str,
    ret_type: Option<VbaType>,
    call: &str,
) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "Sub S()\nDim c As New Class1\nDim v As {type_name}\n{call}\nEnd Sub\n"
    );
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let method = ClassMemberSlot::Method {
        name: "M".to_string(),
        ret_type,
        params: vec![param],
    };
    let classes: HashMap<String, ExternalClass> =
        [("class1".to_string(), ExternalClass { members: vec![method] })].into();
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &classes);
    lower_module_with_classes(&module, &arena, 0x0008, &classes)
        .map(|mut lowered| lowered.procs.remove(0).code)
        .map_err(|error| error.kind)
}

/// The code of a procedure that calls the `Sub` `c.M` with a variable of `ty`.
fn call_with(ty: VbaType, type_name: &str) -> Vec<u8> {
    lower_call(ty, type_name, None, "c.M v").expect("lowers")
}

fn bytes(text: &str) -> Vec<u8> {
    text.split_whitespace().map(|b| u8::from_str_radix(b, 16).unwrap()).collect()
}

#[test]
fn integer_value_is_loaded_by_its_size() {
    assert_eq!(call_with(VbaType::Integer, "Integer"), bytes("6b 76 ff 04 78 ff 24 00 00 0d 1c 00 01 00 14"));
}

#[test]
fn object_value_is_staged() {
    assert_eq!(
        call_with(VbaType::Object, "Object"),
        bytes("6c 74 ff fd 9c 70 ff 04 78 ff 24 00 00 0d 1c 00 01 00 1a 70 ff 14")
    );
}

#[test]
fn a_function_called_as_a_statement_is_refused() {
    for ret_type in [
        VbaType::Byte,
        VbaType::Integer,
        VbaType::Long,
        VbaType::Single,
        VbaType::Double,
        VbaType::Currency,
        VbaType::Variant,
        VbaType::String,
        VbaType::Object,
    ] {
        for call in ["c.M v", "Call c.M(v)"] {
            assert_eq!(
                lower_call(VbaType::Integer, "Integer", Some(ret_type.clone()), call),
                Err(LowerErrorKind::UnsupportedNode),
                "{call} returning {ret_type:?}"
            );
        }
    }
}

#[test]
fn a_sub_is_called_the_same_way_with_the_call_keyword() {
    assert_eq!(
        lower_call(VbaType::Integer, "Integer", None, "Call c.M(v)"),
        Ok(call_with(VbaType::Integer, "Integer"))
    );
}

#[test]
fn a_method_result_of_another_type_is_converted() {
    let code = |ret: VbaType, target: &str| {
        let call = format!("Dim r As {target}\nr = c.M(v)");
        lower_call(VbaType::Long, "Long", Some(ret), &call)
    };
    assert_eq!(
        code(VbaType::Long, "Double"),
        Ok(bytes(
            "04 68 ff 6c 74 ff 04 78 ff 24 00 00 0d 1c 00 01 00 6c 68 ff ec 74 6c ff 14"
        ))
    );
    assert_eq!(
        code(VbaType::Double, "Long"),
        Ok(bytes(
            "04 68 ff 6c 74 ff 04 78 ff 24 00 00 0d 1c 00 01 00 6f 68 ff e8 71 70 ff 14"
        ))
    );
    assert_eq!(code(VbaType::String, "Long"), Err(LowerErrorKind::UnsupportedType));
}

/// `c.M(v)` as a statement brackets the argument. A `ByVal` parameter takes it
/// as it would without brackets; the copy a `ByRef` parameter would take is not
/// implemented.
#[test]
fn a_bracketed_variable_of_a_method_call_statement() {
    assert_eq!(
        lower_call(VbaType::Integer, "Integer", None, "c.M(v)"),
        Ok(call_with(VbaType::Integer, "Integer"))
    );
    assert_eq!(
        lower_method_call((VbaType::Integer, false), "Integer", None, "c.M(v)"),
        Err(LowerErrorKind::UnsupportedNode)
    );
}

/// A string literal or variable goes into a temporary by a copying store for a
/// `ByRef` parameter; a `ByVal` parameter takes it as it is.
#[test]
fn a_held_string_of_a_method_call() {
    let string = |by_val, call| lower_method_call((VbaType::String, by_val), "String", None, call);
    assert_eq!(
        string(false, "c.M \"a\""),
        Ok(bytes(
            "1b 00 00 43 70 ff 04 70 ff 04 78 ff 24 01 00 0d 1c 00 02 00 2f 70 ff 14"
        ))
    );
    assert_eq!(
        string(false, "c.M v"),
        Ok(bytes("04 74 ff 04 78 ff 24 00 00 0d 1c 00 01 00 14"))
    );
    assert_eq!(
        string(true, "c.M v"),
        Ok(bytes("6c 74 ff 04 78 ff 24 00 00 0d 1c 00 01 00 14"))
    );
    assert_eq!(
        string(true, "c.M \"a\""),
        Ok(bytes("1b 00 00 04 78 ff 24 01 00 0d 1c 00 02 00 14"))
    );
}

#[test]
fn a_made_or_converted_string_of_a_method_call_is_refused() {
    for by_val in [false, true] {
        for (type_name, call) in [
            ("Long", "c.M v"),
            ("Long", "c.M (v)"),
            ("Variant", "c.M v"),
            ("String * 4", "c.M v"),
            ("String", "c.M v & \"a\""),
            ("Long", "c.M CStr(v)"),
            ("Long", "c.M 1"),
        ] {
            assert_eq!(
                lower_method_call((VbaType::String, by_val), type_name, None, call),
                Err(LowerErrorKind::UnsupportedNode),
                "{by_val} {type_name} {call}"
            );
        }
    }
}

/// The temporary of an object passed `ByVal` is released after the call, or
/// after the store of a function's result.
#[test]
fn an_object_variable_of_any_class_is_held_and_released() {
    let object = (VbaType::Object, true);
    assert_eq!(
        lower_method_call(object.clone(), "Class1", None, "c.M v"),
        Ok(bytes("6c 74 ff fd 9c 70 ff 04 78 ff 24 00 00 0d 1c 00 01 00 1a 70 ff 14"))
    );
    assert_eq!(
        lower_method_call(object.clone(), "Object", None, "c.M c"),
        Ok(bytes("04 78 ff 56 00 00 fd 9c 70 ff 04 78 ff 24 00 00 0d 1c 00 01 00 1a 70 ff 14"))
    );
    assert_eq!(
        lower_method_call(object, "Object", Some(VbaType::Long), "Dim n As Long\nn = c.M(v)"),
        Ok(bytes(
            "04 68 ff 6c 74 ff fd 9c 6c ff 04 78 ff 24 00 00 0d 1c 00 01 00 6c 68 ff 71 70 ff \
             1a 6c ff 14"
        ))
    );
}

#[test]
fn an_object_passed_to_a_method_any_other_way_is_refused() {
    for (by_val, call) in [(true, "c.M Nothing"), (true, "c.M (v)"), (false, "c.M v")] {
        assert_eq!(
            lower_method_call((VbaType::Object, by_val), "Object", None, call),
            Err(LowerErrorKind::UnsupportedNode),
            "{call}, ByVal {by_val}"
        );
    }
}
